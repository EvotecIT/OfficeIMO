using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal {
    internal static partial class OfficeOpenXmlChartSeriesReader {
        /// <summary>Whether the axes of a bubble chart cannot be read. The rest of its presentation is read like that of other charts.</summary>
        internal static bool HasUnsupportedBubblePresentation(OfficeXmlNode plotArea, OfficeXmlNode bubble, int maximumPointOverrides) {
            if (HasUnsupportedBubbleAxes(plotArea, bubble)) return true;
            if (IsEnabledFlag(bubble.Child(NsC, "bubble3D")) ||
                bubble.Children(NsC, "ser").ToList().Any(series => IsEnabledFlag(series.Child(NsC, "bubble3D")) ||
                    OfficeOpenXmlChartPointStyles.GetBoundedPoints(series, maximumPointOverrides)
                        .Any(point => IsEnabledFlag(point.Child(NsC, "bubble3D")))))
                OfficeOpenXmlChartFidelityScope.Approximate("Three-dimensional bubbles cannot be projected.",
                    "Three-dimensional bubbles are drawn flat.");
            return false;
        }

        // c:bubble3D: present with a val other than false.
        private static bool IsEnabledFlag(OfficeXmlNode flag) =>
            !flag.IsNone && flag.BoolVal() != false;

        private static bool HasUnsupportedBubbleAxes(OfficeXmlNode plotArea, OfficeXmlNode chart) =>
            !TryGetReferencedBubbleAxes(plotArea, chart, out OfficeXmlNode horizontalAxis, out OfficeXmlNode verticalAxis) ||
            horizontalAxis.ChildVal(NsC, "axPos") is not ("b" or "t") || verticalAxis.ChildVal(NsC, "axPos") is not ("l" or "r");

        internal static bool TryGetReferencedBubbleAxes(
            OfficeXmlNode plotArea, OfficeXmlNode chart,
            out OfficeXmlNode horizontalAxis, out OfficeXmlNode verticalAxis) {
            horizontalAxis = OfficeXmlNode.None;
            verticalAxis = OfficeXmlNode.None;
            List<OfficeXmlNode> references =
                chart.Children(NsC, "axId").ToList();
            if (references.Count != 2 ||
                references.Any(axis => axis.UIntVal() == null)) {
                return false;
            }
            uint horizontalId = references[0].UIntVal()!.Value;
            uint verticalId = references[1].UIntVal()!.Value;
            if (horizontalId == verticalId) return false;
            OfficeXmlNode horizontal = plotArea.Children(NsC, "valAx").ToList()
                .FirstOrDefault(axis =>
                    axis.Child(NsC, "axId").UIntVal() == horizontalId);
            OfficeXmlNode vertical = plotArea.Children(NsC, "valAx").ToList()
                .FirstOrDefault(axis =>
                    axis.Child(NsC, "axId").UIntVal() == verticalId);
            if (horizontal.IsNone || vertical.IsNone) return false;
            horizontalAxis = horizontal;
            verticalAxis = vertical;
            return true;
        }

        // Whether a bubble chart shows any label at all. Labels that are switched off need no formatting that can be drawn.
        private static bool HasEnabledBubbleDataLabels(OfficeXmlNode chart) =>
            chart.ContentDescendants(NsC, "showLegendKey").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showVal").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showCatName").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showSerName").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showPercent").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "showBubbleSize").Any(item => item.BoolVal() != false) ||
            chart.ContentDescendants(NsC, "dLbl").Any(label => {
                OfficeXmlNode delete = label.Child(NsC, "delete");
                return !label.Child(NsC, "tx").IsNone &&
                    (delete.IsNone || delete.BoolVal() == false);
            });

    }
}
