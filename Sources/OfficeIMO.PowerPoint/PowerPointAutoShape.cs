using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents an auto shape without a text body.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class PowerPointAutoShape : PowerPointShape {
        internal PowerPointAutoShape(PowerPointSlide slide, OfficeXmlTree tree, int node) : base(slide, tree, node) {
        }

        internal PowerPointAutoShape(OpenXml.PowerPointPartRef part, OfficeXmlTree tree, int node) : base(part, tree, node) {
        }

        internal PowerPointAutoShape(OpenXml.PowerPointPartRef part, OfficeXmlNode element) : base(part, element) {
        }

        /// <summary>
        ///     Gets the preset geometry type of the shape.
        /// </summary>
        public OfficePresetShapeType? ShapeType =>
            ShapePropertiesElement(create: false).Child(OfficeXmlNamespaces.DrawingML, "prstGeom").Attribute("prst") is string token
            && PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out OfficePresetShapeType type) ? type : null;

        /// <summary>
        ///     Sets the fill color.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetFill(OfficeColor color) => FillColor = color;

        /// <summary>
        ///     Sets the outline color and, when given, its physical width.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetStroke(OfficeColor color, OfficeLength? width = null) {
            if (width.HasValue) ToDrawingLineWidth(width.Value, nameof(width));
            OutlineColor = color;
            if (width.HasValue) {
                OutlineWidth = width;
            }
        }
    }
}
