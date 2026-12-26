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
            ReplaceChild(axis, "spPr", deleted ? null : line);
            bool major = look.Lines.TryGetValue(1, out LegacyXlsChartLineFormat? majorLine), minor = look.Lines.TryGetValue(2, out LegacyXlsChartLineFormat? minorLine);
            ApplyGridlines(axis, major, minor, null, null);
            ReplaceChild(axis.Child(C, "majorGridlines"), "spPr", majorLine);
            ReplaceChild(axis.Child(C, "minorGridlines"), "spPr", minorLine);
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
        static void ReplaceChild(OfficeXmlNode owner, string name, LegacyXlsChartLineFormat? line) {
            if (owner.IsNone) return;
            owner.RemoveChildren(C, name);
            if (line == null || line.Automatic || !OfficeColor.TryParse(line.RgbHex, out OfficeColor color)) return;
            OfficeXmlNode properties = owner.New(C, name);
            if (line.Style == 5) ApplyNoLine(properties);
            else ApplyOptionalLine(properties, color, OfficeLength.Points(line.Weight switch { < 0 => 0.25D, 0 => 0.75D, 1 => 1.5D, _ => 2.25D }));
            if (line.Style is > 0 and < 5) {
                OfficeXmlNode outline = properties.Child(A, "ln");
                outline.Append(outline.NewVal(A, "prstDash", line.Style switch { 1 => "dash", 2 => "sysDot", 3 => "dashDot", _ => "lgDashDotDot" }));
            }
            if (owner.LocalName.EndsWith("Gridlines", StringComparison.Ordinal)) owner.Append(properties);
            else InsertAxisShapeProperties(owner, properties);
        }
    }

    private void ApplyLegacyChartAnchor(LegacyXlsDrawingAnchor anchor) {
        if (anchor.StartDx == 0 && anchor.StartDy == 0) return;
        ExcelPartRef worksheet = DrawingsPartRef.ParentWorksheet;
        OfficeXmlNode styles = ExcelDocument.ReadWorkbookStyles(worksheet.PackageWorkbook);
        double digitWidth = ExcelColumnGeometry.GetMaximumDigitWidth(styles, out bool measured);
        // The XLS projection uses 11-point Aptos for its grid. Its maximum digit width
        // is eight pixels at 96 DPI, including on hosts that lack the Office font.
        if (!measured && ExcelDocument.ReadDefaultFont(styles) is { FamilyName: "Aptos", Size: 11D })
            digitWidth = 8D;
        var geometry = ExcelPartRef.CreateGeometryIndex(worksheet, digitWidth);
        OfficeXmlNode marker = GetFromMarker();
        double x = geometry.GetSimpleColumnWidthPixels(anchor.StartColumn + 1) * (anchor.StartDx / 1024d);
        double y = geometry.GetRowHeightPixels(anchor.StartRow + 1) * (anchor.StartDy / 256d);
        marker.Child(Xdr, "colOff").SetInnerText(OfficeLength.Pixels(Math.Round(x)).ToEmus().ToString(CultureInfo.InvariantCulture));
        marker.Child(Xdr, "rowOff").SetInnerText(OfficeLength.Pixels(Math.Round(y)).ToEmus().ToString(CultureInfo.InvariantCulture));
        DrawingsPartRef.SaveRoot();
    }
}
