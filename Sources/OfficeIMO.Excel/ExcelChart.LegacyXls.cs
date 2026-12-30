using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    internal void ApplyLegacyChartMetadata(IReadOnlyList<string?> nameFormulas,
        LegacyXlsChartSheetProperties? properties, LegacyXlsDrawingAnchor? anchor, bool hasLegend,
        IReadOnlyList<bool> countsCategories) {
        OfficeXmlNode chart = ChartNode();
        OfficeXmlNode plot = chart.Child(C, "plotArea");
        foreach (OfficeXmlNode series in plot.Descendants(C, "ser")) {
            uint? index = series.Child(C, "idx").UInt32Val();
            if (index < countsCategories.Count && countsCategories[(int)index!.Value]) {
                series.RemoveChildren(C, "cat");
                series.RemoveChildren(C, "xVal");
            }
            if (!index.HasValue || index.Value >= nameFormulas.Count || nameFormulas[(int)index.Value] is not string formula) continue;

            OfficeXmlNode title = series.Child(C, "tx");
            if (title.IsNone) continue;
            string? cachedName = title.ChildText(C, "v");
            OfficeXmlNode reference = title.Child(C, "strRef");
            if (reference.Exists) {
                reference.Child(C, "f").SetInnerText(formula);
                continue;
            }

            title.RemoveChildren(C, "v");
            reference = title.AppendNew(C, "strRef");
            reference.AppendNew(C, "f").SetInnerText(formula);
            OfficeXmlNode cache = reference.AppendNew(C, "strCache");
            cache.AppendNew(C, "ptCount").SetAttribute("val", cachedName == null ? "0" : "1");
            if (cachedName != null) {
                OfficeXmlNode point = cache.AppendNew(C, "pt");
                point.SetAttribute("idx", "0");
                point.AppendNew(C, "v").SetInnerText(cachedName);
            }
        }
        if (properties != null) {
            chart.Child(C, "plotVisOnly").SetVal(properties.PlotVisibleCellsOnly ? "1" : "0");
            string blanks = properties.EmptyCellPlottingMode switch { 1 => "zero", 2 => "span", _ => "gap" };
            chart.Child(C, "dispBlanksAs").SetVal(blanks);
        }
        if (!hasLegend) chart.RemoveChildren(C, "legend");
        if (anchor != null) ApplyLegacyChartAnchor(anchor);
        Save();
    }

    /// <summary>Gives single columns, bars, slices or bubbles of a series their own fills and borders.</summary>
    internal void SetLegacyPoints(int seriesIndex, LegacyXls.Projection.LegacyXlsEditableChart.Series source) {
        if (source.PointLooks.Count == 0) return;
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            foreach (KeyValuePair<int, LegacyXls.Projection.LegacyXlsEditableChart.Look> point in source.PointLooks) {
                LegacyXls.Projection.LegacyXlsEditableChart.Look look = point.Value;
                // A point without a fill can still hold an unused color.
                OfficeColor? fill = !look.HasNoFill && OfficeColor.TryParse(look.Fill, out OfficeColor color) ? color : null;
                LegacyXlsChartLineFormat? line = look.Border.Line;
                // A point without a fill states its border, which is all that shows of it. Others follow the border of their series.
                bool isBordered = line is { Style: not 5 } && (look.HasNoFill || !line.Automatic && !look.Border.LooksLike(source.Line)) && OfficeColor.TryParse(line.RgbHex, out _);
                bool hidesBorder = line is { Style: 5 } && source.Line.Line is { Style: not 5 } border && (!border.Automatic || source.HasNoFill);
                if (fill == null && !look.HasNoFill && !isBordered && !hidesBorder) continue;
                OfficeOpenXmlChartPointStyles.ApplyPoint(series, (uint)point.Key, new OfficeChartPointStyle(fill, noFill: look.HasNoFill,
                    outlineColor: isBordered ? OfficeColor.Parse(line!.RgbHex) : null, outlineWidth: isBordered ? look.Border.Width : null, showOutline: isBordered ? true : hidesBorder ? false : null));
                if (isBordered) ApplyLegacyDash(series.Children(C, "dPt").ToList().Single(node => node.Child(C, "idx").UInt32Val() == (uint)point.Key).Child(C, "spPr").Child(A, "ln"), line!.Style);
            }
        });
        Save();
    }

    /// <summary>Draws the line of a line or scatter series as a curve.</summary>
    internal void SetSeriesSmooth(int seriesIndex) {
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            OfficeXmlNode smooth = series.Child(C, "smooth");
            if (smooth.IsNone) {
                smooth = series.NewVal(C, "smooth", "1");
                series.InsertBefore(smooth, series.Child(C, "extLst"));
            } else {
                smooth.SetVal("1");
            }
        });
        Save();
    }

    /// <summary>Gives the axes the lines, gridlines, tick marks, labels and crossings of the workbook's records.</summary>
    internal void ApplyLegacyAxes(IReadOnlyDictionary<(OfficeChartAxisGroup Group, ushort Axis), LegacyXls.Projection.LegacyXlsEditableChart.Axis> axes) {
        OfficeXmlNode plot = ChartNode().Child(C, "plotArea");
        foreach (var entry in axes) {
            (OfficeChartAxisGroup group, ushort type) = entry.Key;
            if (type > 2) continue;
            OfficeXmlNode axis = type == 2 ? ResolveAxis(plot, group, AxisKind.Series) : FindLegacyAxis(plot, group, type), crossed = type == 2 ? default : FindLegacyAxis(plot, group, (ushort)(1 - type));
            if (axis.IsNone) continue;
            var look = entry.Value;
            look.Lines.TryGetValue(0, out LegacyXlsChartLineFormat? line);
            bool deleted = line is { Style: 5, AxisVisible: false };
            if (deleted) axis.Child(C, "delete").SetVal("1");
            SetLine(look, axis, 0, deleted ? null : line);
            bool major = look.Lines.TryGetValue(1, out LegacyXlsChartLineFormat? majorLine), minor = look.Lines.TryGetValue(2, out LegacyXlsChartLineFormat? minorLine);
            ApplyGridlines(axis, major, minor, null, null);
            SetLine(look, axis.Child(C, "majorGridlines"), 1, majorLine);
            SetLine(look, axis.Child(C, "minorGridlines"), 2, minorLine);
            if (look.Tick is { } tick) {
                axis.Child(C, "majorTickMark").SetVal(TickMark(tick.MajorTickLocation));
                axis.Child(C, "minorTickMark").SetVal(TickMark(tick.MinorTickLocation));
                axis.Child(C, "tickLblPos").SetVal(tick.LabelLocation switch { 0 => "none", 1 => "low", 2 => "high", _ => "nextTo" });
            }
            if (type == 2 && look.Categories is { } depth) {
                if (depth.Reversed) axis.Child(C, "scaling").Child(C, "orientation").SetVal("maxMin");
                if (depth.LabelInterval > 1) OfficeChartXml.SetOrdered(axis, axis.NewVal(C, "tickLblSkip", depth.LabelInterval), CSerAxView.Order);
                if (depth.TickInterval > 1) OfficeChartXml.SetOrdered(axis, axis.NewVal(C, "tickMarkSkip", depth.TickInterval), CSerAxView.Order);
            }
            if (plot.Parent.Child(C, "view3D").Exists && type < 2 && look.Lines.TryGetValue(3, out LegacyXlsChartLineFormat? edge)) {
                foreach (string name in type == 0 ? new[] { "sideWall", "backWall" } : new[] { "floor" }) {
                    OfficeXmlNode wall = plot.Parent.New(C, name);
                    OfficeXmlNode properties = CreateLegacyArea(wall, look.Wall, edge, look.ExactWidths.TryGetValue(3, out OfficeLength width) ? width : null);
                    if (properties.IsNone) continue;
                    wall.Append(properties);
                    OfficeChartXml.SetOrdered(plot.Parent, wall, CChartView.Order);
                }
            }
            if (crossed.IsNone) continue;
            // Each axis says where the other one crosses it.
            if (look.Categories is { } categories) {
                Cross(crossed, categories.CrossesAtMaximum, categories.CrossingCategory > 1 ? categories.CrossingCategory : null);
                crossed.Child(C, "crossBetween").SetVal(categories.CrossesBetweenTickMarks ? "between" : "midCat");
            } else if (look.Values is { } values) {
                Cross(crossed, values.MaximumCrossing, values.AutoCrossingValue
                    ? null : LegacyXls.Projection.LegacyXlsEditableChart.Limit(values, values.CrossingValue));
            }
        }
        Save();

        static string TickMark(byte location) => (location & 3) switch { 1 => "in", 2 => "out", 3 => "cross", _ => "none" };

        static void Cross(OfficeXmlNode axis, bool atMaximum, double? at) =>
            ApplyAxisCrossing(axis, atMaximum ? OfficeChartAxisCrossingPosition.Maximum : OfficeChartAxisCrossingPosition.AutoZero, atMaximum ? null : at);

        // An automatic line stays without stored formatting.
        static void SetLine(LegacyXls.Projection.LegacyXlsEditableChart.Axis look, OfficeXmlNode owner, ushort target, LegacyXlsChartLineFormat? line) {
            if (owner.IsNone) return;
            owner.RemoveChildren(C, "spPr");
            OfficeXmlNode properties = CreateLegacyLine(owner, line, look.ExactWidths.TryGetValue(target, out OfficeLength exact) ? exact : null);
            if (properties.IsNone) return;
            if (owner.LocalName.EndsWith("Gridlines", StringComparison.Ordinal)) owner.Append(properties);
            else InsertAxisShapeProperties(owner, properties);
        }
    }

    /// <summary>Gives the texts of the chart the fonts and colors of the workbook's records.</summary>
    internal void ApplyLegacyTextLooks(LegacyXlsWorkbook workbook, LegacyXls.Projection.LegacyXlsEditableChart.TextLook? all,
        LegacyXls.Projection.LegacyXlsEditableChart.TextLook? title, LegacyXls.Projection.LegacyXlsEditableChart.TextLook? legend,
        IReadOnlyDictionary<(OfficeChartAxisGroup Group, ushort Axis), LegacyXls.Projection.LegacyXlsEditableChart.Axis> axes) {
        if (all != null) {
            foreach (OfficeXmlNode properties in ChartNode().Parent.Descendants(A, "defRPr").ToList()) Apply(properties, all);
        }
        if (Font(title) is { } titleFont) SetTitleTextStyle(Size(titleFont), titleFont.Bold, titleFont.Italic, Color(title!), titleFont.Name);
        legend = Font(legend) == null ? all : legend; // A legend without a font of its own has the one of the chart.
        if (Font(legend) is { } legendFont) SetLegendTextStyle(Size(legendFont), legendFont.Bold, legendFont.Italic, Color(legend!), legendFont.Name);
        foreach (var entry in axes) {
            (OfficeChartAxisGroup group, ushort type) = entry.Key;
            if (type > 2) continue;
            if (Font(entry.Value.Labels) is { } labels) {
                OfficeColor color = Color(entry.Value.Labels!);
                if (type == 0) SetCategoryAxisLabelTextStyle(Size(labels), labels.Bold, labels.Italic, color, labels.Name, group);
                else SetAxisLabelTextStyle(group, type == 2 ? AxisKind.Series : AxisKind.Value, Size(labels), labels.Bold, labels.Italic, color, labels.Name);
            }
            if (Font(entry.Value.Title) is { } caption) {
                OfficeColor color = Color(entry.Value.Title!);
                if (type == 0) SetCategoryAxisTitleTextStyle(Size(caption), caption.Bold, caption.Italic, color, caption.Name, group);
                else SetAxisTitleTextStyle(group, type == 2 ? AxisKind.Series : AxisKind.Value, Size(caption), caption.Bold, caption.Italic, color, caption.Name);
            }
        }
        Save();

        LegacyXlsFont? Font(LegacyXls.Projection.LegacyXlsEditableChart.TextLook? look) =>
            look != null && workbook.GetFont(look.FontIndex) is { } font && !string.IsNullOrWhiteSpace(font.Name) ? font : null;

        static OfficeLength? Size(LegacyXlsFont font) => font.Size is >= 1D and <= 409D ? OfficeLength.Points(font.Size.Value) : null;

        // An automatic chart text is black.
        static OfficeColor Color(LegacyXls.Projection.LegacyXlsEditableChart.TextLook look) =>
            OfficeColor.TryParse(look.Color, out OfficeColor color) ? color : OfficeColor.FromRgb(0, 0, 0);

        void Apply(OfficeXmlNode properties, LegacyXls.Projection.LegacyXlsEditableChart.TextLook look) {
            if (Font(look) is { } font) ApplyTextStyle(properties, Size(font), font.Bold, font.Italic, Color(look), font.Name);
        }
    }

    private void ApplyLegacyChartAnchor(LegacyXlsDrawingAnchor anchor) {
        if (anchor.StartDx == 0 && anchor.StartDy == 0) return;
        ExcelPartRef worksheet = DrawingsPartRef.ParentWorksheet;
        OfficeXmlNode styles = ExcelDocument.ReadWorkbookStyles(worksheet.PackageWorkbook);
        double digitWidth = ExcelColumnGeometry.GetMaximumDigitWidth(styles, out _);
        var geometry = ExcelPartRef.CreateGeometryIndex(worksheet, digitWidth);
        OfficeXmlNode marker = GetFromMarker();
        double x = geometry.GetSimpleColumnWidthPixels(anchor.StartColumn + 1) * (anchor.StartDx / 1024d);
        double y = geometry.GetRowHeightPixels(anchor.StartRow + 1) * (anchor.StartDy / 256d);
        marker.Child(Xdr, "colOff").SetInnerText(OfficeLength.Pixels(Math.Round(x)).ToEmus().ToString(CultureInfo.InvariantCulture));
        marker.Child(Xdr, "rowOff").SetInnerText(OfficeLength.Pixels(Math.Round(y)).ToEmus().ToString(CultureInfo.InvariantCulture));
        DrawingsPartRef.SaveRoot();
    }
}
