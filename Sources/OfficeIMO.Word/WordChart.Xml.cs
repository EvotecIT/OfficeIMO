using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Element helpers for chart markup. New elements are always created from the element they go under, so they take
    /// that element's namespace and place in its chart part's tree.
    /// </summary>
    public partial class WordChart {
        private const int NsC = OfficeXmlNamespaces.Chart;
        private const int NsA = OfficeXmlNamespaces.DrawingML;
        private const int NsWp = OfficeXmlNamespaces.WordprocessingDrawing;
        private const int NsR = OfficeXmlNamespaces.Relationships;
        private const int NsMc = OfficeXmlNamespaces.MarkupCompatibility;
        private const string ChartNamespaceUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        /// <summary>Creates a child of <paramref name="parent"/> and appends it.</summary>
        private static OfficeXmlNode AddC(OfficeXmlNode parent, string localName) => parent.AppendNew(NsC, localName);

        /// <summary>Creates a child of <paramref name="parent"/> with a <c>val</c> attribute and appends it.</summary>
        private static OfficeXmlNode AddC(OfficeXmlNode parent, string localName, string value) => parent.AppendVal(NsC, localName, value);

        private static OfficeXmlNode AddC(OfficeXmlNode parent, string localName, bool value) => parent.AppendVal(NsC, localName, OfficeChartXml.Text(value));

        private static OfficeXmlNode AddC(OfficeXmlNode parent, string localName, uint value) => parent.AppendVal(NsC, localName, OfficeChartXml.Text(value));

        private static OfficeXmlNode AddA(OfficeXmlNode parent, string localName) => parent.AppendNew(NsA, localName);

        /// <summary>Creates a detached child for <paramref name="context"/>, the element it will go under.</summary>
        private static OfficeXmlNode NewC(OfficeXmlNode context, string localName) => context.CreateElement(NsC, localName);

        /// <summary>Creates a detached child for <paramref name="context"/> with a <c>val</c> attribute.</summary>
        private static OfficeXmlNode NewC(OfficeXmlNode context, string localName, string value) => context.CreateVal(NsC, localName, value);

        private static OfficeXmlNode NewC(OfficeXmlNode context, string localName, bool value) => context.CreateVal(NsC, localName, OfficeChartXml.Text(value));

        private static OfficeXmlNode NewC(OfficeXmlNode context, string localName, uint value) => context.CreateVal(NsC, localName, OfficeChartXml.Text(value));

        /// <summary>Appends a leaf element holding <paramref name="text"/>, such as <c>c:v</c> or <c>c:formatCode</c>.</summary>
        private static OfficeXmlNode AddText(OfficeXmlNode parent, int namespaceId, string localName, string text) {
            OfficeXmlNode child = parent.AppendNew(namespaceId, localName);
            child.SetInnerText(text);
            return child;
        }

        /// <summary>The chart's <c>c:plotArea</c>, looking through <c>mc:AlternateContent</c>; or none.</summary>
        private static OfficeXmlNode PlotAreaOf(OfficeXmlNode chart) => SelectedChild(chart, NsC, "plotArea");

        /// <summary>
        /// The chart for reading as a whole: the chart itself, or, when its markup holds <c>mc:AlternateContent</c>, a
        /// copy of its chart space with each block resolved to the branch Word selects. The copy stays attached to
        /// <paramref name="part"/>, so readers resolve the part's color map and chart styles for it. The chart part
        /// is not changed.
        /// </summary>
        private static OfficeXmlNode ResolvedForReading(OfficeXmlNode chart, IOfficeChartPart? part) {
            if (chart.IsNone || chart.Parent.IsNone || !WordAlternateContentResolver.HasAlternateContent(chart)) return chart;
            byte[] markup = chart.Parent.OuterXml();
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            if (part != null) OfficeOpenXmlChartTextReader.AttachChartPart(tree, part);
            OfficeXmlNode copy = new OfficeXmlNode(tree, tree.Root).Child(NsC, "chart");
            WordAlternateContentResolver.FlattenSelectedBranches(copy);
            return copy;
        }

        /// <summary>
        /// The relationship id of the chart a drawing shows: the <c>c:chart</c> at
        /// wp:inline or wp:anchor/a:graphic/a:graphicData/c:chart of the drawing's own frame. An <c>mc:AlternateContent</c>
        /// at any step contributes the branch Word selects. A chart anywhere else, such as in vendor
        /// or extension markup, is not.
        /// </summary>
        private static string? ChartReferenceId(OfficeXmlNode drawing) {
            OfficeXmlNode graphic = SelectedChild(DrawingFrame(drawing), NsA, "graphic");
            OfficeXmlNode reference = SelectedChild(SelectedChild(graphic, NsA, "graphicData"), NsC, "chart");
            return reference.IsNone ? null : reference.Attribute(NsR, "id");
        }

        /// <summary>The drawing's wp:inline or wp:anchor frame, looking through <c>mc:AlternateContent</c>; a frame in a shape group itself; or none.</summary>
        private static OfficeXmlNode DrawingFrame(OfficeXmlNode drawing) =>
            drawing.LocalName == "graphicFrame" ? drawing : WordDrawingLayoutReader.Frame(drawing);

        /// <summary>Whether a graphic frame in a shape group shows a chart that is drawn. The chart is then read through the frame.</summary>
        internal static bool IsChartFrame(OfficeXmlNode frame) => ChartReferenceId(frame) != null || IsDrawnChartEx(frame);

        /// <summary>The first child with this name, looking through <c>mc:AlternateContent</c>; or none.</summary>
        private static OfficeXmlNode SelectedChild(OfficeXmlNode parent, int namespaceId, string localName) =>
            WordAlternateContentResolver.EffectiveChild(parent, namespaceId, localName);

        /// <summary>
        /// The element's children in document order, each <c>mc:AlternateContent</c> replaced by the children of the
        /// branch Word selects.
        /// </summary>
        private static IEnumerable<OfficeXmlNode> SelectedChildren(OfficeXmlNode parent) =>
            WordAlternateContentResolver.EnumerateEffectiveChildren(parent);

        /// <summary>The plot area's chart groups, such as <c>c:barChart</c>, including those in a selected compatibility branch.</summary>
        private static IEnumerable<OfficeXmlNode> ChartGroups(OfficeXmlNode plot) {
            foreach (OfficeXmlNode child in SelectedChildren(plot)) {
                if (IsChartGroup(child)) yield return child;
            }
        }

        /// <summary>A chart group's <c>c:ser</c> children, including those in a selected compatibility branch.</summary>
        private static IEnumerable<OfficeXmlNode> GroupSeries(OfficeXmlNode group) {
            foreach (OfficeXmlNode child in SelectedChildren(group)) {
                if (child.Is(NsC, "ser")) yield return child;
            }
        }

        /// <summary>
        /// The element an element belongs to, above any <c>mc:AlternateContent</c> branch it sits in: the chart group of
        /// a series, or the plot area of a chart group.
        /// </summary>
        private static OfficeXmlNode ContentParent(OfficeXmlNode element) {
            OfficeXmlNode parent = element.Parent;
            while (parent.Is(NsMc, "Choice") || parent.Is(NsMc, "Fallback") || parent.Is(NsMc, "AlternateContent")) parent = parent.Parent;
            return parent;
        }

        /// <summary>Whether a chart child is an axis.</summary>
        private static bool IsAxis(OfficeXmlNode element) =>
            element.Is(NsC, "catAx") || element.Is(NsC, "valAx") || element.Is(NsC, "dateAx") || element.Is(NsC, "serAx");

        /// <summary>Whether a plot area child is a chart group, such as <c>c:barChart</c>.</summary>
        private static bool IsChartGroup(OfficeXmlNode element) =>
            element.NamespaceId == NsC && element.LocalName.EndsWith("Chart", StringComparison.Ordinal);

        /// <summary>The plotted series: the <c>c:ser</c> children of the plot area's chart groups, in document order.</summary>
        private static IEnumerable<OfficeXmlNode> PlottedSeries(OfficeXmlNode plot) {
            foreach (OfficeXmlNode group in ChartGroups(plot)) {
                foreach (OfficeXmlNode series in GroupSeries(group)) yield return series;
            }
        }
    }
}
