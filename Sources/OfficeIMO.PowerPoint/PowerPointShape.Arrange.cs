using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public abstract partial class PowerPointShape {
        // Shapes at the top of a slide go through the slide, which keeps its shape list and extension markup in order;
        // others, such as the children of a group, move within their parent element.
        private bool OnSlideTree => OwnerSlide != null && XmlElement.Parent.Is(OfficeXmlNamespaces.PresentationML, "spTree");

        /// <summary>
        ///     Moves the shape to the front (top) of the z-order within its parent.
        /// </summary>
        public void BringToFront() {
            if (OnSlideTree) {
                OwnerSlide!.BringToFront(this);
                return;
            }
            OfficeXmlNode element = XmlElement;
            OfficeXmlNode parent = element.Parent;
            if (parent.IsNone) {
                return;
            }

            element.Remove();
            parent.Append(element);
            OwnerPartRef.MarkEdited();
        }

        /// <summary>
        ///     Moves the shape to the back (bottom) of the z-order within its parent.
        /// </summary>
        public void SendToBack() {
            if (OnSlideTree) {
                OwnerSlide!.SendToBack(this);
                return;
            }
            OfficeXmlNode element = XmlElement;
            OfficeXmlNode parent = element.Parent;
            if (parent.IsNone) {
                return;
            }

            element.Remove();

            // The group's own properties stay first.
            OfficeXmlNode insertBefore = default;
            foreach (OfficeXmlNode child in parent.Children()) {
                if (child.Is(OfficeXmlNamespaces.PresentationML, "nvGrpSpPr") || child.Is(OfficeXmlNamespaces.PresentationML, "grpSpPr")) {
                    continue;
                }
                insertBefore = child;
                break;
            }

            parent.InsertBefore(element, insertBefore);
            OwnerPartRef.MarkEdited();
        }

        /// <summary>
        ///     Moves the shape one step forward in the z-order within its parent.
        /// </summary>
        public void BringForward() {
            if (OnSlideTree) {
                OwnerSlide!.BringForward(this);
                return;
            }
            OfficeXmlNode element = XmlElement;
            OfficeXmlNode next = element.NextSibling;
            while (!next.IsNone && !IsDrawingElement(next)) next = next.NextSibling;
            if (next.IsNone) return;
            OfficeXmlNode after = next.NextSibling;
            OfficeXmlNode parent = element.Parent;
            element.Remove();
            parent.InsertBefore(element, after);
            OwnerPartRef.MarkEdited();
        }

        /// <summary>
        ///     Moves the shape one step backward in the z-order within its parent.
        /// </summary>
        public void SendBackward() {
            if (OnSlideTree) {
                OwnerSlide!.SendBackward(this);
                return;
            }
            OfficeXmlNode element = XmlElement;
            OfficeXmlNode previous = element.PreviousSibling;
            while (!previous.IsNone && !IsDrawingElement(previous)) previous = previous.PreviousSibling;
            if (previous.IsNone) return;
            OfficeXmlNode parent = element.Parent;
            element.Remove();
            parent.InsertBefore(element, previous);
            OwnerPartRef.MarkEdited();
        }
    }
}
