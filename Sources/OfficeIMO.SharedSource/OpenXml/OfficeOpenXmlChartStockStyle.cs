using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Styles the series of a stock chart.</summary>
internal static class OfficeOpenXmlChartStockStyle {
    /// <summary>
    /// Hides the connecting line: the high-low lines and up and down bars carry the chart. A high-low-close chart marks
    /// the closing value.
    /// </summary>
    internal static void Apply(OfficeXmlNode series, int index, int seriesCount) {
        OfficeXmlNode properties = ChildOrAdd(series, NsC, "spPr", CLineSerView.Order);
        OfficeXmlNode outline = ChildOrAdd(properties, NsA, "ln", DmlShapePropertiesView.Order);
        outline.SetAttribute("w", "28575");
        SetOrdered(outline, outline.CreateElement(NsA, "noFill"), DmlLinePropertiesView.Order);
        OfficeXmlNode marker = ChildOrAdd(series, NsC, "marker", CLineSerView.Order);
        bool close = seriesCount == 3 && index == 2;
        SetOrdered(marker, marker.CreateVal(NsC, "symbol", close ? "dash" : "none"), CMarkerView.Order);
        if (close) SetOrdered(marker, marker.CreateVal(NsC, "size", "5"), CMarkerView.Order);
    }

    private static OfficeXmlNode ChildOrAdd(OfficeXmlNode parent, int namespaceId, string localName, OfficeXmlChildOrder order) {
        OfficeXmlNode child = parent.Child(namespaceId, localName);
        return child.Exists ? child : parent.InsertOrdered(parent.CreateElement(namespaceId, localName), order);
    }
}
