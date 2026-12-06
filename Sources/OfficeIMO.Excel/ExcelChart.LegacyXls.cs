using System.Globalization;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    internal void ApplyLegacyChartMetadata(IReadOnlyList<string?> nameFormulas, LegacyXlsChartBarOptions? bar, bool hasLegend) {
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
                OfficeXmlNode gapWidth = layer.Child(C, "gapWidth");
                if (gapWidth.Exists) gapWidth.SetVal(bar.GapWidthPercentage.ToString(CultureInfo.InvariantCulture));
                OfficeXmlNode overlap = layer.Child(C, "overlap");
                if (overlap.Exists) overlap.SetVal(bar.OverlapPercentage.ToString(CultureInfo.InvariantCulture));
                else if (bar.OverlapPercentage != 0 && gapWidth.Exists)
                    gapWidth.InsertAfterSelf(layer.NewVal(C, "overlap", bar.OverlapPercentage.ToString(CultureInfo.InvariantCulture)));
            }
        }
        if (!hasLegend) chart.RemoveChildren(C, "legend");
        Save();
    }
}
