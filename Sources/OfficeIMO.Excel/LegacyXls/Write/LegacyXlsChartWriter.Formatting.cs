using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal sealed partial class LegacyXlsChartWriter {
        private const double EmusPerPoint = 12700d;
        private const string DefaultFontName = "Calibri";
        private static readonly OfficeColor White = OfficeColor.FromRgb(255, 255, 255), Black = OfficeColor.FromRgb(0, 0, 0);

        private readonly IOfficeChartPart _chartPart;
        private readonly OfficeOpenXmlChartAutomaticColors.SeriesResolutionContext _automaticColors;

        private OfficeColor Dark => OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(_scheme, "dk1") ?? Black;

        // Excel draws axes, gridlines and data tables without a color in this tint of the text color: 868686 for black.
        private OfficeColor AutomaticLine => OfficeOpenXmlChartAutomaticColors.ChartTint(Dark, 0.7625d);

        private enum TextKind { Label, AxisTitle, ChartTitle }

        /// <summary>A color as chart records hold it: its red, green and blue, and its place in the workbook palette.</summary>
        private readonly record struct ChartColor(uint Rgb, ushort Index);

        /// <summary>A line: its color, or null for no line; its dash and its width as the format numbers them.</summary>
        private readonly record struct Line(ChartColor? Color, ushort Dash, short Width, double Points = 0d, string? DashName = null) {
            /// <summary>Whether the numbered width or dash only comes close to the line.</summary>
            internal bool IsApproximate => DashName is not (null or "solid" or "dash" or "dashDot" or "lgDashDotDot")
                || Math.Abs(Points - (Width switch { < 0 => 0.25d, 0 => 1d, 1 => 2d, _ => 3d })) > 0.01d;
        }

        private readonly record struct TextStyle(ushort Font, ChartColor Color, ushort? Rotation);

        private ChartColor ToChartColor(OfficeColor color) {
            ushort index = _resources.Fonts.GetNearestColorIndex(color, out bool isExact);
            if (!isExact) Lose("exact colors, because the workbook already uses the 56 the format has room for");
            return new ChartColor((uint)(color.R | color.G << 8 | color.B << 16), index);
        }

        private OfficeColor? ResolveColor(OfficeXmlNode fill) {
            if (fill.Descendants(A, "alpha").Any(alpha => alpha.Val() is not ("100000" or "100%"))) Lose("transparency");
            return OfficeOpenXmlThemeColorResolver.ResolveColor(fill, _scheme, colorMap: OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(_chartPart));
        }

        private void ReportEffects(OfficeXmlNode properties) {
            if (properties.Child(A, "effectLst").FirstChild.Exists || properties.Child(A, "effectDag").FirstChild.Exists
                || properties.Child(A, "sp3d").FirstChild.Exists) Lose("shadows, glow and other effects");
        }

        /// <summary>The color a shape is filled with, or null for no fill.</summary>
        private OfficeColor? ReadFill(OfficeXmlNode properties, OfficeColor? automatic) {
            ReportEffects(properties);
            if (properties.Child(A, "noFill").Exists) return null;
            if (properties.Child(A, "solidFill") is var solid && solid.Exists) return ResolveColor(solid) ?? automatic;
            OfficeXmlNode gradient = properties.Child(A, "gradFill"), pattern = properties.Child(A, "pattFill");
            if (gradient.IsNone && pattern.IsNone && properties.Child(A, "blipFill").IsNone) return automatic;
            Lose("gradient, pattern and picture fills, which become one color");
            return (gradient.Exists ? ResolveColor(gradient.Child(A, "gsLst").Child(A, "gs"))
                : pattern.Exists ? ResolveColor(pattern.Child(A, "fgClr")) : null) ?? automatic;
        }

        private Line ReadLine(OfficeXmlNode properties, OfficeColor? automatic, double automaticWidth = 0.75d) {
            OfficeXmlNode line = properties.Child(A, "ln");
            OfficeColor? color = line.Child(A, "noFill").Exists ? null : line.Child(A, "solidFill") is var solid && solid.Exists ? ResolveColor(solid) ?? automatic : automatic;
            if (line.Child(A, "gradFill").Exists || line.Child(A, "pattFill").Exists) Lose("gradient and pattern lines");
            if (color == null) return new Line(null, 5, -1);
            double width = line.Int64Attribute("w") / EmusPerPoint ?? automaticWidth;
            short weight = Model.LegacyXlsChartLineFormat.GetWeight(width);
            string? dashName = line.ChildVal(A, "prstDash");
            ushort dash = dashName switch {
                "dash" or "sysDash" or "lgDash" => 1,
                "dot" or "sysDot" => 2,
                "dashDot" or "sysDashDot" or "lgDashDot" => 3,
                "lgDashDotDot" or "sysDashDotDot" => 4,
                _ => 0
            };
            if (line.Child(A, "custDash").Exists) Lose("custom dashes");
            return new Line(ToChartColor(color.Value), dash, weight, width, dash == 0 ? null : dashName);
        }

        private byte[] WriteLine(Line line, int flags = 0) {
            using var stream = new MemoryStream();
            WriteUInt32(stream, line.Color?.Rgb ?? 0U);
            WriteUInt16(stream, line.Dash);
            WriteUInt16(stream, unchecked((ushort)line.Width));
            WriteUInt16(stream, (ushort)(flags | (line.Color == null ? 8 : 0)));
            WriteUInt16(stream, line.Color?.Index ?? 0x4d);
            byte[] record = stream.ToArray();
            WriteRecord(0x1007, record);
            return record;
        }

        private byte[] WriteArea(OfficeColor? fill, bool invertsNegative = false) {
            ChartColor? color = fill == null ? null : ToChartColor(fill.Value);
            using var stream = new MemoryStream();
            WriteUInt32(stream, color?.Rgb ?? 0x00ffffffU);
            WriteUInt32(stream, color == null ? 0U : 0x00ffffffU);
            WriteUInt16(stream, (ushort)(color == null ? 0 : 1));
            WriteUInt16(stream, (ushort)(invertsNegative && color != null ? 2 : 0));
            WriteUInt16(stream, color?.Index ?? 0x4e);
            WriteUInt16(stream, (ushort)(color == null ? 0x4d : 9));
            byte[] record = stream.ToArray();
            WriteRecord(0x100a, record);
            return record;
        }

        // Excel uses the exact lines and markers of a line series only while its fill is automatic.
        private void WriteAutomaticArea() {
            using var stream = new MemoryStream();
            stream.Write(new byte[10], 0, 10);
            WriteUInt16(stream, 1);
            WriteUInt16(stream, 0x4d);
            WriteUInt16(stream, 0x4d);
            WriteRecord(0x100a, stream.ToArray());
        }

        // Texts pass no number for their frame, and keep the closest line the format has.
        private void WriteFrame(OfficeXmlNode properties, bool sizesItself, OfficeColor? defaultFill, OfficeColor? defaultLine, int? number = null) {
            WriteRecord(0x1032, 0, sizesItself ? 3 : 2);
            Begin();
            Line line = ReadLine(properties, defaultLine);
            byte[] lineRecord = WriteLine(line), areaRecord = WriteArea(ReadFill(properties, defaultFill));
            if (number is int context) {
                EnterBlock(FrameBlock, context);
                WriteExactLine(0, line, lineRecord, areaRecord);
                LeaveBlock();
            } else if (line.Points > 3.01d) {
                Lose("lines wider than 3 points around titles and labels");
            }
            End();
        }

        private bool VariesColors(Group group) => group.Node.Child(C, "varyColors") is var vary && vary.Exists && vary.BoolVal() != false
            && (group.IsRound || _series.Count == 1 && group.Kind is not ("areaChart" or "surfaceChart"));

        private void WriteSeriesFormat(Series series, int index) {
            Group group = _groups[series.Group];
            if (group.Kind == "surfaceChart") {
                WriteSurfaceFormats(series, index);
                return;
            }
            OfficeXmlNode properties = series.Node.Child(C, "spPr");
            OfficeColor automatic = OfficeOpenXmlChartAutomaticColors.ResolveSeries(series.Node, _scheme, _automaticColors, useSpreadsheetDefaultTheme: true) ?? AutomaticLine;
            WriteDataFormat(series, group, index, null, properties, properties, automatic, series.Node.Child(C, "marker"), series.Node.Child(C, "explosion").Int32Val() ?? 0, series.Node);

            // The slice that stands for the second plot follows the points.
            bool hasRest = group.Kind == "ofPieChart";
            int count = series.Values.Count + (hasRest ? 1 : 0);
            OfficeColor[]? pointColors = VariesColors(group)
                ? OfficeOpenXmlChartAutomaticColors.ResolvePoints(_chartSpace, series.Values.Count, _scheme, useSpreadsheetDefaultTheme: true, chartPart: _chartPart, hasRest) : null;
            // A slice without its own color takes the next one of the chart's palette, unless the series has a color.
            bool usesPalette = pointColors != null && !HasFill(properties);
            var points = new Dictionary<uint, OfficeXmlNode>();
            foreach (OfficeXmlNode point in series.Node.Children(C, "dPt")) {
                if (point.Child(C, "idx").UInt32Val() is uint number && number < count) points[number] = point;
            }
            if (usesPalette && count > MaximumFormattedPoints) Lose($"automatic colors of points after the first {MaximumFormattedPoints:N0}");
            for (uint number = 0; number < count; number++) {
                bool hasOwnFormat = points.TryGetValue(number, out OfficeXmlNode point);
                if (!hasOwnFormat && (!usesPalette || number >= MaximumFormattedPoints)) continue;
                OfficeXmlNode own = point.Child(C, "spPr");
                ReportEffects(own);
                // A point that has only a fill or only a line keeps the other one of its series.
                WriteDataFormat(series, group, index, (int)number, HasFill(own) ? own : properties, own.Child(A, "ln").Exists ? own : properties, usesPalette && number < pointColors!.Length ? pointColors[number] : automatic,
                    point.Child(C, "marker") is var marker && marker.Exists ? marker : series.Node.Child(C, "marker"),
                    point.Child(C, "explosion").Int32Val() ?? series.Node.Child(C, "explosion").Int32Val() ?? 0, hasOwnFormat ? point : series.Node);
            }
        }

        private static bool HasFill(OfficeXmlNode properties) => properties.Child(A, "solidFill").Exists || properties.Child(A, "gradFill").Exists
            || properties.Child(A, "pattFill").Exists || properties.Child(A, "blipFill").Exists || properties.Child(A, "noFill").Exists;

        private void WriteDataFormat(Series series, Group group, int index, int? point, OfficeXmlNode filled, OfficeXmlNode outlined, OfficeColor automatic,
            OfficeXmlNode marker, int explosion, OfficeXmlNode owner) {
            bool isLine = group.DrawsLines;
            WriteRecord(0x1006, point ?? 0xffff, index, index, 0);
            Begin();
            WriteBarShape(group, series.Node);
            Line line = ReadLine(outlined, isLine ? automatic : null, isLine ? 2.25d : 0.75d);
            byte[] lineRecord = WriteLine(line);
            byte[]? areaRecord = null, markerRecord = null;
            if (isLine) {
                ReadFill(filled, null);
                WriteAutomaticArea();
            } else {
                areaRecord = WriteArea(ReadFill(filled, automatic), invertsNegative: group.Kind is "barChart" or "bubbleChart" && OfficeOpenXmlChartPlotDetails.InvertsNegativeValues(owner));
            }
            WriteRecord(0x100b, Math.Max(0, Math.Min(explosion, 400)));
            if (isLine) {
                if (OfficeOpenXmlChartPlotDetails.IsSmoothed(series.Node)) WriteRecord(0x105d, 1);
                markerRecord = WriteMarker(series, group, marker, line.Color == null ? automatic : ResolveLineColor(outlined) ?? automatic);
            }
            // A point follows its series, and a series its chart.
            if (group.Kind == "bubbleChart" && IsOn(new[] { owner, series.Node, group.Node }.Select(node => node.Child(C, "bubble3D")).FirstOrDefault(flag => flag.Exists))) WriteRecord(0x105d, 2);
            if (point == null && ReadLabelFlags(series, LabelsOf(series.Node)) is int labels && labels != 0) WriteRecord(0x100c, labels);
            EnterBlock(DataFormatBlock, index, point ?? 0xffff);
            WriteExactLine(0, line, lineRecord, areaRecord);
            if (markerRecord != null && markerRecord[8] != 0) WriteExactMarker(marker, markerRecord);
            LeaveBlock();
            End();
        }

        private OfficeColor? ResolveLineColor(OfficeXmlNode properties) =>
            properties.Child(A, "ln").Child(A, "solidFill") is var fill && fill.Exists ? ResolveColor(fill) : null;

        private byte[] WriteMarker(Series series, Group group, OfficeXmlNode marker, OfficeColor automatic) {
            string? symbol = marker.ChildVal(C, "symbol");
            if (symbol == "picture") Lose("picture markers");
            int kind = symbol switch {
                "none" => 0,
                null when group.Kind == "radarChart" && group.Node.ChildVal(C, "radarStyle") != "marker" => 0,
                "square" => 1,
                "diamond" => 2,
                "triangle" => 3,
                "x" => 4,
                "star" => 5,
                "dot" => 6,
                "dash" => 7,
                "circle" => 8,
                "plus" => 9,
                _ => OfficeOpenXmlChartAutomaticColors.ResolveMarker(series.Node.Child(C, "idx").UInt32Val() ?? 0U) switch {
                    OfficeChartMarkerShape.Square => 1,
                    OfficeChartMarkerShape.Diamond => 2,
                    OfficeChartMarkerShape.Triangle => 3,
                    OfficeChartMarkerShape.X => 4,
                    OfficeChartMarkerShape.Star => 5,
                    OfficeChartMarkerShape.Dot => 6,
                    OfficeChartMarkerShape.Dash => 7,
                    OfficeChartMarkerShape.Circle => 8,
                    _ => 9
                }
            };
            OfficeXmlNode properties = marker.Child(C, "spPr");
            // Crosses, stars and pluses are drawn with lines only.
            OfficeColor? fill = kind is 0 or 4 or 5 or 9 ? null : ReadFill(properties, automatic);
            OfficeColor? border = properties.Child(A, "ln").Child(A, "noFill").Exists ? null : ResolveLineColor(properties) ?? automatic;
            ChartColor inside = ToChartColor(fill ?? White), outside = ToChartColor(border ?? White);
            using var stream = new MemoryStream();
            WriteUInt32(stream, outside.Rgb);
            WriteUInt32(stream, inside.Rgb);
            WriteUInt16(stream, (ushort)kind);
            WriteUInt16(stream, (ushort)((fill == null ? 0x10 : 0) | (border == null ? 0x20 : 0)));
            WriteUInt16(stream, outside.Index);
            WriteUInt16(stream, inside.Index);
            int size = marker.Child(C, "size").Int32Val() ?? OfficeOpenXmlChartAutomaticColors.ResolveMarkerSize(OfficeOpenXmlChartAutomaticColors.ReadStyle(_chartSpace));
            WriteUInt32(stream, (uint)(Math.Max(2, Math.Min(size, 72)) * 20));
            byte[] record = stream.ToArray();
            WriteRecord(0x1009, record);
            return record;
        }

        private static OfficeXmlNode LabelsOf(OfficeXmlNode series) {
            OfficeXmlNode own = series.Child(C, "dLbls");
            return own.Exists ? own : series.Parent.Child(C, "dLbls");
        }

        // 1 value, 2 percent, 4 category and percent, 16 category, 32 bubble size, 64 series name.
        private int ReadLabelFlags(Series series, OfficeXmlNode labels, OfficeXmlNode all = default) {
            if (labels.IsNone || IsOn(labels.Child(C, "delete"))) return 0;
            bool Shows(string name) => IsOn(OwnOrShared(labels, all.IsNone ? labels : all, name));
            if (_groups[series.Group].Kind == "surfaceChart") return 0;
            bool isPie = _groups[series.Group].IsRound, category = Shows("showCatName"), percent = isPie && Shows("showPercent");
            return (Shows("showVal") ? 1 : 0) | (percent ? 2 : 0) | (percent && category ? 4 : 0) | (category ? 0x10 : 0) | (Shows("showSerName") ? 0x40 : 0)
                | (_groups[series.Group].Kind == "bubbleChart" && Shows("showBubbleSize") ? 0x20 : 0);
        }

        // The label of a point takes what it leaves out from the labels of its series, and those from the labels of the chart group.
        private static OfficeXmlNode OwnOrShared(OfficeXmlNode labels, OfficeXmlNode all, string name) =>
            new[] { labels, all, all.Parent.Parent.Child(C, "dLbls") }.Select(source => source.Child(C, name)).FirstOrDefault(item => item.Exists);

        // The font, place and number format of a series' labels are a text linked to all its points.
        private void WriteLabelText(Series series, int index) {
            WritePointLabels(series, index);
            OfficeXmlNode labels = LabelsOf(series.Node);
            if (ReadLabelFlags(series, labels) != 0 || !IsOn(labels.Child(C, "delete")) && IsOn(OwnOrShared(labels, labels, "showLegendKey"))) WriteLabel(series, labels, labels, index, 0xffff);
        }

        private void WriteLabel(Series series, OfficeXmlNode labels, OfficeXmlNode all, int index, int point) {
            int flags = ReadLabelFlags(series, labels, all), place = 0;
            bool isDeleted = IsOn(labels.Child(C, "delete")), key = !isDeleted && IsOn(Own("showLegendKey"));
            string? text = isDeleted ? null : ReadTitleText(labels);
            // Own words show without any other part, and stand for the value then.
            if (flags == 0 && text != null) flags = 1;
            byte[]? contents = null;
            // A point without a label has a hidden text.
            int textFlags = 0x40;
            if (flags != 0 || key) {
                // The text itself names one part, or the category and percentage. A record of its own holds any other parts and what stands between them.
                string? separator = Own("separator") is var between && between.Exists ? between.InnerText : null;
                bool isListed = flags is not (0 or 1 or 2 or 0x16 or 0x10 or 0x20) || flags == 0x16 && separator != null;
                // Excel stores its usual sign as an empty text.
                if (isListed && flags != 0x40 && separator?.Length == 0) Lose("parts of data labels with nothing between them");
                if (isListed) contents = BuildLabelContents(flags, separator ?? string.Empty);
                bool value = (flags & 1) != 0, percent = (flags & 2) != 0, category = (flags & 0x10) != 0;
                textFlags = (text == null ? 0x10 : 0) | (key ? 2 : 0) | (value ? 4 : 0) | (flags == 0x16 ? 0x0800 : 0)
                    | (percent ? 0x1000 : 0) | ((flags & 0x20) != 0 && !value && !percent && !category ? 0x2000 : 0) | (category && !value && (!percent || flags == 0x16) ? 0x4000 : 0);
                place = Own("dLblPos").Attribute("val") switch {
                    "outEnd" => 1, "inEnd" => 2, "ctr" => 3, "inBase" => 4, "t" => 5, "b" => 6, "l" => 7, "r" => 8, "bestFit" => 9, _ => 0
                };
            }
            OfficeXmlNode format = Own("numFmt"), look = Own("txPr");
            int? numberFormat = format.Exists && format.BooleanAttribute("sourceLinked") != true ? FindNumberFormat(format) : null;
            WriteText(ReadTextStyle(labels.Child(C, "tx").Child(C, "rich").Exists ? labels : look, TextKind.Label), (4, index, point), text, labels.Child(C, "spPr"), textFlags, place, numberFormat, contents);

            OfficeXmlNode Own(string name) => OwnOrShared(labels, all, name);
        }

        private byte[] BuildLabelContents(int flags, string separator) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x086b);
            stream.Write(new byte[10], 0, 10);
            WriteUInt16(stream, (ushort)(((flags & 0x40) != 0 ? 1 : 0) | ((flags & 0x10) != 0 ? 2 : 0) | ((flags & 1) != 0 ? 4 : 0) | ((flags & 2) != 0 ? 8 : 0) | ((flags & 0x20) != 0 ? 0x10 : 0)));
            if (separator.Length > MaximumTextLength) {
                separator = separator.Substring(0, MaximumTextLength);
                Lose($"text beyond {MaximumTextLength} characters in a label");
            }
            WriteUInt16(stream, (ushort)separator.Length);
            return separator.Length == 0 ? stream.ToArray() : Combine(stream.ToArray(), new byte[] { 1 }, System.Text.Encoding.Unicode.GetBytes(separator));
        }

        private void WriteChartTitle() {
            OfficeXmlNode title = _chart.Child(C, "title");
            string? automatic = OfficeOpenXmlChartPlotSemantics.ReadAutomaticTitle(_chart, _series.Count == 1 ? _series[0].NameText : null);
            if ((ReadTitleText(title) ?? automatic) is not string text) return;
            WriteText(ReadTextStyle(title, TextKind.ChartTitle), (1, 0, 0), text, title.Child(C, "spPr"), automatic != null ? 0x10 : 0);
        }

        private string? ReadTitleText(OfficeXmlNode title) {
            OfficeXmlNode source = title.Child(C, "tx");
            if (source.Child(C, "strRef") is var reference && reference.Exists) {
                Lose("titles that follow a cell, which keep the current text");
                return ReadCachedText(reference.Child(C, "strCache"));
            }
            string text = string.Join("\n", source.Child(C, "rich").Children(A, "p").ToList()
                .Select(paragraph => string.Concat(paragraph.Descendants(A, "t").Select(item => item.InnerText))));
            return string.IsNullOrWhiteSpace(text) ? null : text;
        }

        /// <summary>Reads the text style of an owner: its own runs first, then its defaults and those of the chart.</summary>
        private TextStyle ReadTextStyle(OfficeXmlNode owner, TextKind kind) {
            OfficeXmlNode rich = owner.Child(C, "tx").Child(C, "rich"), body = owner.Child(C, "txPr");
            if (owner.LocalName == "txPr") body = owner;
            OfficeXmlNode[] runs = rich.Descendants(A, "rPr").ToArray();
            if (runs.Length > 1 && runs.Skip(1).Any(run => run.OuterXmlText() != runs[0].OuterXmlText())) Lose("different fonts within one title");
            OfficeXmlNode[] own = runs.Take(1).Concat(rich.Descendants(A, "defRPr").Take(1)).Concat(body.Descendants(A, "defRPr").Take(1)).ToArray();
            // An axis title of runs that states no defaults takes those of drawings instead of the chart's: 18 points and not bold.
            bool isPlain = kind == TextKind.AxisTitle && rich.Exists && !rich.Descendants(A, "defRPr").Any();
            OfficeXmlNode shared = _chartSpace.Child(C, "txPr").Descendants(A, "defRPr").FirstOrDefault();
            OfficeXmlNode[] all = own.Concat(new[] { shared }).ToArray();

            string? Read(string name) => all.Select(node => node.Attribute(name)).FirstOrDefault(value => value != null);
            bool? ReadFlag(string name) => (isPlain ? own : all).Select(node => node.BooleanAttribute(name)).FirstOrDefault(value => value != null);
            double size = own.Select(node => node.Int64Attribute("sz")).FirstOrDefault(value => value != null) / 100d
                ?? (isPlain ? 18d : shared.Int64Attribute("sz") / 100d is double inherited ? kind == TextKind.ChartTitle ? inherited * 1.2d : inherited : kind == TextKind.ChartTitle ? 18d : 10d);
            string name = all.Select(node => node.Child(A, "latin").Attribute("typeface")).FirstOrDefault(value => !string.IsNullOrWhiteSpace(value)) ?? "+mn-lt";
            OfficeXmlNode fill = all.Select(node => node.Child(A, "solidFill")).FirstOrDefault(node => node.Exists);
            ChartColor color = ToChartColor((fill.Exists ? ResolveColor(fill) : null)
                ?? OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(_scheme, "dk1") ?? Black);
            ushort font = _resources.Fonts.GetChartFontIndex(name.StartsWith("+", StringComparison.Ordinal) ? DefaultFontName : name,
                name.StartsWith("+mj", StringComparison.Ordinal) ? "major" : name.StartsWith("+mn", StringComparison.Ordinal) ? "minor" : null,
                Math.Max(1d, Math.Min(size, 409d)), color.Index, ReadFlag("b") ?? (kind != TextKind.Label && !isPlain), ReadFlag("i") ?? false,
                Read("u") is { } underline and not "none" ? underline == "dbl" ? (byte)2 : (byte)1 : (byte)0, Read("strike") is { } strike and not "noStrike");

            // The chart holds counter-clockwise degrees as 0 to 90, clockwise ones as 91 to 180, and stacked letters as 255.
            OfficeXmlNode layout = rich.Child(A, "bodyPr") is var richBody && richBody.Exists ? richBody : body.Child(A, "bodyPr");
            ushort? rotation = null;
            if (layout.Attribute("vert") is "wordArtVert" or "wordArtVertRtl") rotation = 255;
            else if (layout.Int64Attribute("rot") is long angle && Math.Abs(angle) <= 5400000L) {
                int degrees = (int)Math.Round(angle / 60000d);
                rotation = (ushort)(degrees <= 0 ? -degrees : 90 + degrees);
            }
            return new TextStyle(font, color, rotation);
        }

        /// <summary>Writes a text: one of the chart's defaults, or a title or label linked to what it describes.</summary>
        private void WriteText(TextStyle style, (int Object, int Series, int Point)? link, string? text = null, OfficeXmlNode shape = default,
            int flags = 0, int place = 0, int? numberFormat = null, byte[]? contents = null) {
            using (var stream = new MemoryStream()) {
                stream.WriteByte(2);
                stream.WriteByte(2);
                WriteUInt16(stream, 1);
                WriteUInt32(stream, style.Color.Rgb);
                stream.Write(new byte[16], 0, 16);
                WriteUInt16(stream, (ushort)(link == null ? 0x30 : flags));
                WriteUInt16(stream, style.Color.Index);
                WriteUInt16(stream, (ushort)place);
                WriteUInt16(stream, style.Rotation ?? 0);
                WriteRecord(0x1025, stream.ToArray());
            }
            Begin();
            WritePosition(2, 2, 0, 0, 0, 0);
            WriteRecord(0x1026, style.Font);
            WriteDataSource(0, null, isText: true, (ushort)(numberFormat ?? 0), numberFormat != null);
            if (text != null) WriteRecord(0x100d, BuildText(text));
            if (link is { } target) {
                if (target.Object == 4) EnterBlock(TextBlock, 5, target.Point, target.Series);
                if (shape.Exists) WriteFrame(shape, sizesItself: true, defaultFill: null, defaultLine: null);
                WriteRecord(0x1027, target.Object, target.Series, target.Point);
                if (contents != null) {
                    OpenBlocks();
                    WriteRecord(0x086b, contents);
                }
                if (target.Object == 4) LeaveBlock();
            }
            End();
        }

        // The program places the legend itself; these are its estimated place and size in 1/4000 of the chart.
        private (int X, int Y, int Width, int Height) EstimateLegend(string position) {
            bool isVertical = position is not ("t" or "b");
            double lineHeight = 14d, letterWidth = 5.5d;
            int[] lengths = _groups[0].IsRound
                ? _series[0].Categories?.Cache.Children(C, "pt").ToList().Select(point => (point.ChildText(C, "v") ?? "").Length).ToArray() ?? new[] { 2 }
                // The bands of a surface are named after the numbers they lie between.
                : _groups[0].Kind == "surfaceChart" ? Enumerable.Repeat(8, 5).ToArray()
                : _series.Select(series => (series.NameText ?? "Series").Length).ToArray();
            if (lengths.Length == 0) lengths = new[] { 4 };
            double width = isVertical ? lengths.Max() * letterWidth + 34d : lengths.Sum(length => length * letterWidth + 34d);
            double height = isVertical ? lengths.Length * lineHeight + 6d : lineHeight + 6d;
            int spanX = (int)Math.Min(3600d, width / _width * 4000d), spanY = (int)Math.Min(3600d, height / _height * 4000d);
            int x = position switch { "l" => 60, "t" or "b" => (4000 - spanX) / 2, _ => 3940 - spanX };
            int y = position switch { "t" => 500, "tr" => 60, "b" => 3940 - spanY, _ => (4000 - spanY) / 2 };
            // A left or right legend is recognized by the half of the chart it starts in, so a wide one keeps to it.
            if (position is "r" or "tr") x = Math.Max(x, 2040);
            return (x, y, spanX, spanY);
        }

        private void WriteLegend() {
            OfficeXmlNode legend = _chart.Child(C, "legend");
            if (legend.IsNone) return;
            if (legend.Children(C, "legendEntry").ToList().Any(entry => _groups[0].Kind != "surfaceChart" || !IsOn(entry.Child(C, "delete")))) Lose("hidden legend entries");
            string position = legend.ChildVal(C, "legendPos") ?? "r";
            (int x, int y, int spanX, int spanY) = EstimateLegend(position);
            TextStyle style = ReadTextStyle(legend.Child(C, "txPr"), TextKind.Label);

            using (var stream = new MemoryStream()) {
                foreach (int value in new[] { x, y, spanX, spanY }) WriteUInt32(stream, (uint)value);
                stream.WriteByte(position switch { "b" => 0, "tr" => 1, "t" => 2, "l" => 4, _ => 3 });
                stream.WriteByte(1);
                WriteUInt16(stream, (ushort)(position is "t" or "b" ? 0x0f : 0x1f));
                WriteRecord(0x1015, stream.ToArray());
            }
            Begin();
            WritePosition(5, 2, x, y, 0, 0);
            WriteText(style, link: null);
            EnterBlock(LegendBlock, 1);
            WriteFrame(legend.Child(C, "spPr"), sizesItself: true, defaultFill: null, defaultLine: null, number: 0);
            LeaveBlock();
            End();
        }
    }
}
