using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents a grouped set of shapes.
    /// </summary>
    public sealed class PowerPointGroupShape : PowerPointShape {
        internal PowerPointGroupShape(PowerPointPartRef part, OfficeXmlNode element) : base(part, element) {
        }

        internal PowerPointGroupShape(PowerPointSlide slide, OfficeXmlTree tree, int node) : base(slide, tree, node) {
        }

        internal PowerPointGroupShape(OpenXml.PowerPointPartRef part, OfficeXmlTree tree, int node) : base(part, tree, node) {
        }

        private PowerPointSlide RequireSlide() =>
            OwnerSlide ?? throw new InvalidOperationException("The group's shapes can only be read from a group on a slide.");

        /// <summary>Gets the shapes directly inside the group, in drawing order.</summary>
        /// <exception cref="InvalidOperationException">The group is not on a slide.</exception>
        public IReadOnlyList<PowerPointShape> Shapes => RequireSlide().GetGroupChildren(this);

        /// <summary>Gets the text boxes directly inside the group.</summary>
        public IReadOnlyList<PowerPointTextBox> TextBoxes => Shapes.OfType<PowerPointTextBox>().ToList();

        /// <summary>Gets the pictures directly inside the group.</summary>
        public IReadOnlyList<PowerPointImage> Images => Shapes.OfType<PowerPointImage>().ToList();

        /// <summary>Gets the tables directly inside the group.</summary>
        public IReadOnlyList<PowerPointTable> Tables => Shapes.OfType<PowerPointTable>().ToList();

        /// <summary>Gets the charts directly inside the group.</summary>
        public IReadOnlyList<PowerPointChart> Charts => Shapes.OfType<PowerPointChart>().ToList();

        /// <summary>Gets the coordinate space the group's shapes are laid out in.</summary>
        /// <remarks>This is the group's child offset and extent when present, otherwise the bounds of its shapes.</remarks>
        public OfficeRect ChildBounds => PowerPointSlide.GetGroupChildBounds(this, Shapes);

        /// <summary>Removes the group and puts its shapes back on the slide in the group's place.</summary>
        /// <returns>The shapes that were inside the group.</returns>
        public IReadOnlyList<PowerPointShape> Ungroup() => RequireSlide().UngroupShape(this);

    }
}
