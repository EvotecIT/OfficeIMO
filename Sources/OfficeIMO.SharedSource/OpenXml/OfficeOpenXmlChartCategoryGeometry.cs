using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads native bar spacing and category point placement into the shared chart layout.</summary>
internal static class OfficeOpenXmlChartCategoryGeometry {
    /// <summary>Reads the gap width and overlap of the first bar group on an axis group.</summary>
    internal static (int Gap, int Overlap)? ReadBars(OfficeXmlNode plot, OfficeChartAxisGroup axisGroup) {
        OfficeOpenXmlChartAxisGroups.Groups groups = OfficeOpenXmlChartAxisGroups.Create(plot);
        foreach (OfficeXmlNode bars in plot.Children()) {
            if (!bars.IsChart("barChart") && !bars.IsChart("bar3DChart") || groups.Read(bars) != axisGroup) continue;
            bool clustered = (bars.ChildVal(NsC, "grouping") ?? "clustered") == "clustered";
            // Stacked groups share one slot per stack, so their native 100% overlap has no further effect.
            return (bars.Child(NsC, "gapWidth").UShortVal() is ushort gap ? Math.Min((int)gap, 500) : 150,
                clustered && bars.Child(NsC, "overlap").SByteVal() is sbyte overlap ? Math.Max(-100, Math.Min(100, (int)overlap)) : 0);
        }
        return null;
    }

    /// <summary>Applies the first bar group's gap width and overlap and the category crossing of its value axis.</summary>
    internal static OfficeChartLayout WithCategoryGeometry(this OfficeChartLayout layout, OfficeXmlNode plot,
        OfficeXmlNode scheme = default, OfficeOpenXmlChartSourceFormats.CellReader? cells = null) {
        if (plot.IsNone) return layout;
        layout = layout.WithPlotDetails(plot, scheme, cells);
        OfficeXmlNode highLow = default;
        foreach (OfficeXmlNode element in plot.Children()) {
            if (!(element.IsChart("lineChart") || element.IsChart("line3DChart") || element.IsChart("stockChart"))) continue;
            highLow = element.Child(NsC, "hiLowLines");
            if (!highLow.IsNone) break;
        }
        if (!highLow.IsNone) {
            OfficeXmlNode outline = highLow.Child(NsC, "spPr").Child(NsA, "ln");
            bool hidden = !outline.Child(NsA, "noFill").IsNone;
            OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveColor(outline.Child(NsA, "solidFill"), scheme);
            double? width = outline.IntAttr("w") is int emus && emus > 0 && emus <= 1584 * 12700 ? emus / 12700D : null;
            layout = layout with { ShowHighLowLines = !hidden, HighLowLineColor = color ?? OfficeOpenXmlChartPlotDetails.ReadDarkColor(scheme),
                HighLowLineWidth = OfficeLength.Points(width ?? 1D) };
        }
        if ((ReadBars(plot, OfficeChartAxisGroup.Primary) ?? ReadBars(plot, OfficeChartAxisGroup.Secondary)) is { } bars)
            layout = layout with { BarGapWidthPercent = bars.Gap, BarOverlapPercent = bars.Overlap };
        OfficeXmlNode categoryLayer = default;
        foreach (OfficeXmlNode element in plot.Children()) {
            if (element.IsChart("lineChart") || element.IsChart("line3DChart") || element.IsChart("areaChart") ||
                element.IsChart("area3DChart") || element.IsChart("barChart") || element.IsChart("bar3DChart") ||
                element.IsChart("stockChart") || element.IsChart("surfaceChart") || element.IsChart("surface3DChart")) {
                categoryLayer = element;
                break;
            }
        }
        var axisIds = new List<uint>();
        if (!categoryLayer.IsNone) {
            foreach (OfficeXmlNode id in categoryLayer.Children(NsC, "axId")) axisIds.Add(id.UIntVal() ?? 0U);
        }
        OfficeXmlNode valueAxis = default;
        foreach (OfficeXmlNode axis in plot.Children(NsC, "valAx")) {
            if (axis.Child(NsC, "axId").UIntVal() is uint id && axisIds.Contains(id)) {
                valueAxis = axis;
                break;
            }
        }
        return layout with { CategoryPointsOnTickMarks = valueAxis.ChildVal(NsC, "crossBetween") == "midCat" };
    }
}
