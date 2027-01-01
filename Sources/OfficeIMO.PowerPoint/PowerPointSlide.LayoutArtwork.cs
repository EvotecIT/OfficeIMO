using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        /// Moves the last shapes of the slide, from <paramref name="firstShape"/> on, to a copy of its layout, which the slide then uses.
        /// Other slides can take the same layout and show the same shapes. The shapes the caller holds are no longer usable.
        /// </summary>
        internal PowerPointSlideLayout MoveShapesToNewLayout(int firstShape, string name) {
            PowerPointDocument document = OwnerDocument ?? throw new InvalidOperationException("The slide is not part of a presentation.");
            PowerPointSlideLayout layout = (Layout ?? throw new InvalidOperationException("The slide has no layout.")).Duplicate(name);
            PowerPointPartRef source = PartRef, target = layout.PartRef;
            OfficeXmlNode tree = target.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "spTree");
            uint id = MaximumDrawingId(tree);
            foreach (PowerPointShape shape in ShapeList.Skip(firstShape).ToArray()) {
                OfficeXmlNode node = shape.XmlElement;
                RehomePackageLayoutRelationships(document, node, source, target);
                ShapeList.Remove(shape);
                OfficeXmlNode moved = tree.InsertBefore(new OfficeXmlNode(tree.Tree!, tree.Tree!.ImportFragment(node.Tree!, node.Node)), FindTerminalPresentationExtension(tree));
                node.Remove();
                Number(moved);
            }
            SetLayout(layout);
            document.CollectUnusedPackageLayoutContent(source);
            source.MarkEdited();
            target.MarkEdited();
            return layout;

            void Number(OfficeXmlNode node) {
                if (node.LocalName == "cNvPr") node.SetUInt32Attribute("id", ++id);
                foreach (OfficeXmlNode child in node.Children()) Number(child);
            }
        }

        private static uint MaximumDrawingId(OfficeXmlNode node) {
            uint id = node.LocalName == "cNvPr" ? node.UInt32Attribute("id") ?? 0U : 0U;
            foreach (OfficeXmlNode child in node.Children()) id = Math.Max(id, MaximumDrawingId(child));
            return id;
        }
    }
}
