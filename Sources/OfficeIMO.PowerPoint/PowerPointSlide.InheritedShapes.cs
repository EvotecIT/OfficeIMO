using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        /// Returns layout and master shapes that are inherited by this slide for export adapters.
        /// </summary>
        internal IReadOnlyList<PowerPointShape> GetInheritedShapesForExport() {
            var shapes = new List<PowerPointShape>();
            foreach (PowerPointPartRef part in InheritedShapeParts()) {
                foreach (OfficeXmlNode element in ShownElements(ShapeTree(part), part)) {
                    PowerPointShape? shape = WrapSlideShape(element, part);
                    // Placeholders supply geometry and text styles. Their prompts appear only on the editing canvas.
                    if (shape != null && !shape.HasPlaceholderShape) shapes.Add(shape);
                }
            }
            return shapes;
        }

        /// <summary>The master and layout whose shapes the slide shows, in drawing order.</summary>
        private IEnumerable<PowerPointPartRef> InheritedShapeParts() {
            PowerPointPartRef slide = PartRef;
            if (slide.Root.BooleanAttribute("showMasterSp") == false) yield break;

            PowerPointPartRef layout = slide.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
            if (layout.Root.BooleanAttribute("showMasterSp") != false) {
                yield return layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);
            }
            yield return layout;
        }

        private static OfficeXmlNode ShapeTree(PowerPointPartRef part) =>
            part.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "spTree");
    }
}
