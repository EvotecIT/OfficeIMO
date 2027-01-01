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
            PowerPointSlideLayout current = Layout ?? throw new InvalidOperationException("The slide has no layout.");
            // PowerPoint takes the first layout with the name when it exports a slide on its own or inserts it into another presentation.
            var names = new HashSet<string>(document.SlideMasters.SelectMany(static master => master.Layouts).Select(static item => item.Name), StringComparer.OrdinalIgnoreCase);
            string ownName = name;
            for (int number = 2; names.Contains(ownName); number++) ownName = name + " " + number.ToString(System.Globalization.CultureInfo.InvariantCulture);
            PowerPointSlideLayout layout = current.Duplicate(ownName);
            PowerPointPartRef source = PartRef, target = layout.PartRef;
            // PowerPoint replaces a layout of a known type with that of the other presentation, and the shapes with it.
            target.Root.RemoveAttribute("type");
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

        /// <summary>Removes the placeholders of a layout that hold no text of its slides, such as those it got from the layout it was copied from.</summary>
        internal static void RemoveUnusedPlaceholders(PowerPointSlideLayout layout) {
            static bool IsTitle(PowerPointShape shape) => shape.ShapePlaceholderType is PowerPointPlaceholderType.Title or PowerPointPlaceholderType.CenteredTitle;
            var used = new HashSet<bool>(layout.Slides.SelectMany(static slide => slide.Shapes).Where(static shape => shape.ShapePlaceholderElement.Exists).Select(IsTitle));
            foreach (PowerPointShape shape in layout.Shapes.Where(shape => shape.ShapePlaceholderElement.Exists && !used.Contains(IsTitle(shape))).ToArray()) shape.Remove();
            layout.PartRef.MarkEdited();
        }

        private static uint MaximumDrawingId(OfficeXmlNode node) {
            uint id = node.LocalName == "cNvPr" ? node.UInt32Attribute("id") ?? 0U : 0U;
            foreach (OfficeXmlNode child in node.Children()) id = Math.Max(id, MaximumDrawingId(child));
            return id;
        }
    }
}
