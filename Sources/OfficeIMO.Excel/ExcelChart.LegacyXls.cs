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
        LegacyXlsChartSheetProperties? properties, LegacyXlsDrawingAnchor anchor, bool hasLegend) {
        OfficeXmlNode chart = ChartNode();
        OfficeXmlNode plot = chart.Child(C, "plotArea");
        foreach (OfficeXmlNode series in plot.Descendants(C, "ser")) {
            uint? index = series.Child(C, "idx").UInt32Val();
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
