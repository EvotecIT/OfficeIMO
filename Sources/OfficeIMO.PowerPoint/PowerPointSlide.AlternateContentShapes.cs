using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        /// Counts the markup-compatibility blocks in the slide's shape tree, including those inside groups.
        /// The shape model does not load them, so their content (equations, ink, newer object kinds and
        /// their fallback pictures) has no wrapper.
        /// </summary>
        internal (int Shapes, int Equations) CountAlternateContentShapes() {
            OfficeXmlNode tree = PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "spTree");
            int shapes = 0, equations = 0;
            CountAlternateContentShapes(tree, ref shapes, ref equations);
            return (shapes, equations);
        }

        private static void CountAlternateContentShapes(OfficeXmlNode container, ref int shapes, ref int equations) {
            if (container.IsNone) return;
            foreach (OfficeXmlNode child in container.Children()) {
                if (child.Is(OfficeXmlNamespaces.PresentationML, "grpSp")) {
                    CountAlternateContentShapes(child, ref shapes, ref equations);
                } else if (child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    shapes++;
                    if (child.Descendants(OfficeXmlNamespaces.Math, "oMath").Count > 0) equations++;
                }
            }
        }
    }
}
