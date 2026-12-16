using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    /// <summary>Settings for a connector created by <c>VisioPage.AddConnector</c>.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioConnectorOptions {
        /// <summary>Connector id, or null for the next free id.</summary>
        public string? Id { get; set; }

        /// <summary>Line geometry. Null keeps the default: dynamic routing between shapes, a straight line between free points.</summary>
        public OfficeConnectorKind? Kind { get; set; }

        /// <summary>
        /// Whether Visio routes the connector dynamically. Null uses dynamic routing between shapes unless <see cref="Kind"/> is set,
        /// and never for free connectors.
        /// </summary>
        public bool? DynamicRouting { get; set; }

        /// <summary>Preferred side of the start shape. Ignored for free connectors.</summary>
        public VisioSide StartSide { get; set; } = VisioSide.Auto;

        /// <summary>Preferred side of the end shape. Ignored for free connectors.</summary>
        public VisioSide EndSide { get; set; } = VisioSide.Auto;

        /// <summary>Arrowhead at the start, or null for none.</summary>
        public OfficeLineMarkerKind? StartArrow { get; set; }

        /// <summary>Arrowhead at the end, or null for none.</summary>
        public OfficeLineMarkerKind? EndArrow { get; set; }

        /// <summary>Line color, or null for black.</summary>
        public OfficeColor? StrokeColor { get; set; }

        /// <summary>Line width, or null for Visio's default hairline of one point.</summary>
        public OfficeLength? StrokeWidth { get; set; }

        /// <summary>Line dash style, or null for a solid line.</summary>
        public OfficeStrokeDashStyle? StrokeDashStyle { get; set; }

        /// <summary>Connector label text.</summary>
        public string? Label { get; set; }

        internal void ApplyTo(VisioConnector connector, bool attached) {
            if (DynamicRouting == true || (attached && DynamicRouting == null && Kind == null)) {
                connector.DynamicRouting = true;
            } else {
                connector.Kind = Kind ?? OfficeConnectorKind.Straight;
            }

            if (StartArrow.HasValue) connector.StartArrow = StartArrow;
            if (EndArrow.HasValue) connector.EndArrow = EndArrow;
            if (StrokeColor.HasValue) connector.StrokeColor = StrokeColor.Value;
            if (StrokeWidth.HasValue) connector.StrokeWidth = StrokeWidth.Value;
            if (StrokeDashStyle.HasValue) connector.StrokeDashStyle = StrokeDashStyle;
            if (Label != null) connector.Label = Label;
        }
    }
}
