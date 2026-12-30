using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    internal void ApplyLegacyChartMetadata(IReadOnlyList<string?> nameFormulas, LegacyXlsChartBarOptions? bar,
        LegacyXlsChartSheetProperties? properties, LegacyXlsDrawingAnchor anchor, bool hasLegend,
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
        if (bar != null) {
            OfficeXmlNode layer = plot.Child(C, "barChart");
            if (layer.Exists) {
                // BIFF counts the space between bars: bars that overlap have a negative number.
                int bars = -bar.OverlapPercentage;
                OfficeXmlNode gapWidth = layer.Child(C, "gapWidth");
                if (gapWidth.Exists) gapWidth.SetVal(bar.GapWidthPercentage.ToString(CultureInfo.InvariantCulture));
                OfficeXmlNode overlap = layer.Child(C, "overlap");
                if (overlap.Exists) overlap.SetVal(bars.ToString(CultureInfo.InvariantCulture));
                else if (bars != 0 && gapWidth.Exists)
                    gapWidth.InsertAfterSelf(layer.NewVal(C, "overlap", bars.ToString(CultureInfo.InvariantCulture)));
            }
        }
        if (properties != null) {
            chart.Child(C, "plotVisOnly").SetVal(properties.PlotVisibleCellsOnly ? "1" : "0");
            string blanks = properties.EmptyCellPlottingMode switch { 1 => "zero", 2 => "span", _ => "gap" };
            chart.Child(C, "dispBlanksAs").SetVal(blanks);
        }
        if (!hasLegend) chart.RemoveChildren(C, "legend");
        ApplyLegacyChartAnchor(anchor);
        Save();
    }

    /// <summary>Gives single columns, bars or slices of a series their own fill colors.</summary>
    internal void SetLegacyPointColors(int seriesIndex, IReadOnlyDictionary<int, string> colors) {
        if (colors.Count == 0) return;
        ApplySeriesByIndex(seriesIndex, (OfficeXmlNode series) => {
            foreach (KeyValuePair<int, string> point in colors) {
                if (OfficeColor.TryParse(point.Value, out OfficeColor color))
                    OfficeOpenXmlChartPointStyles.ApplyPoint(series, (uint)point.Key, new OfficeChartPointStyle(fillColor: color));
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
            if (type > 1) continue;
            OfficeXmlNode axis = Find(group, type), crossed = Find(group, (ushort)(1 - type));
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
            if (crossed.IsNone) continue;
            // Each axis says where the other one crosses it.
            if (look.Categories is { } categories) {
                Cross(crossed, categories.CrossesAtMaximum, categories.CrossingCategory > 1 ? categories.CrossingCategory : null);
                crossed.Child(C, "crossBetween").SetVal(categories.CrossesBetweenTickMarks ? "between" : "midCat");
            } else if (look.Values is { } values) {
                Cross(crossed, values.MaximumCrossing, values.AutoCrossingValue || double.IsNaN(values.CrossingValue) || double.IsInfinity(values.CrossingValue)
                    ? null : values.CrossingValue);
            }
        }
        Save();

        OfficeXmlNode Find(OfficeChartAxisGroup group, ushort type) => plot.Child(C, "catAx").IsNone && plot.Child(C, "dateAx").IsNone
            ? group == OfficeChartAxisGroup.Secondary ? OfficeXmlNode.None : type == 0 ? ResolveScatterXAxis(plot) : ResolveScatterYAxis(plot)
            : ResolveAxis(plot, group, type == 0 ? AxisKind.Category : AxisKind.Value);

        static string TickMark(byte location) => (location & 3) switch { 1 => "in", 2 => "out", 3 => "cross", _ => "none" };

        static void Cross(OfficeXmlNode axis, bool atMaximum, double? at) =>
            ApplyAxisCrossing(axis, atMaximum ? OfficeChartAxisCrossingPosition.Maximum : OfficeChartAxisCrossingPosition.AutoZero, atMaximum ? null : at);

        // An automatic line stays without stored formatting.
        static void SetLine(LegacyXls.Projection.LegacyXlsEditableChart.Axis look, OfficeXmlNode owner, ushort target, LegacyXlsChartLineFormat? line) {
            if (owner.IsNone) return;
            owner.RemoveChildren(C, "spPr");
            if (line == null || line.Automatic || !OfficeColor.TryParse(line.RgbHex, out OfficeColor color)) return;
            OfficeXmlNode properties = owner.New(C, "spPr");
            if (line.Style == 5) ApplyNoLine(properties);
            else ApplyOptionalLine(properties, color, look.ExactWidths.TryGetValue(target, out OfficeLength exact) ? exact : line.Width);
            if (line.Style is > 0 and < 5) {
                OfficeXmlNode outline = properties.Child(A, "ln");
                outline.Append(outline.NewVal(A, "prstDash", line.Style switch { 1 => "dash", 2 => "sysDot", 3 => "dashDot", _ => "lgDashDotDot" }));
            }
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
            if (type > 1) continue;
            if (Font(entry.Value.Labels) is { } labels) {
                OfficeColor color = Color(entry.Value.Labels!);
                if (type == 0) SetCategoryAxisLabelTextStyle(Size(labels), labels.Bold, labels.Italic, color, labels.Name, group);
                else SetValueAxisLabelTextStyle(Size(labels), labels.Bold, labels.Italic, color, labels.Name, group);
            }
            if (Font(entry.Value.Title) is { } caption) {
                OfficeColor color = Color(entry.Value.Title!);
                if (type == 0) SetCategoryAxisTitleTextStyle(Size(caption), caption.Bold, caption.Italic, color, caption.Name, group);
                else SetValueAxisTitleTextStyle(Size(caption), caption.Bold, caption.Italic, color, caption.Name, group);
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
