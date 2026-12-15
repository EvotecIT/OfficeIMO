namespace OfficeIMO.PowerPoint {
    /// <summary>Options for a connector added with <see cref="PowerPointSlide.AddConnector(PowerPointShape, PowerPointShape, PowerPointConnectorOptions?)" />.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class PowerPointConnectorOptions {
        /// <summary>The connector's geometry: straight, elbow or curved. Straight by default.</summary>
        public OfficeConnectorKind Kind { get; set; } = OfficeConnectorKind.Straight;

        /// <summary>The connector's name. A unique name is generated when omitted.</summary>
        public string? Name { get; set; }

        /// <summary>The connection site of the start shape, or null for the site closest to the end shape.</summary>
        public int? StartSite { get; set; }

        /// <summary>The connection site of the end shape, or null for the site closest to the start shape.</summary>
        public int? EndSite { get; set; }

        /// <summary>The stroke color, or null for the default text color.</summary>
        public OfficeColor? StrokeColor { get; set; }

        /// <summary>The stroke width, or null for one point.</summary>
        public OfficeLength? StrokeWidth { get; set; }

        /// <summary>The stroke dash style, or null for a solid line.</summary>
        public OfficeStrokeDashStyle? StrokeDashStyle { get; set; }

        /// <summary>The arrowhead at the start, or null for none.</summary>
        public OfficeLineMarkerKind? StartArrow { get; set; }

        /// <summary>The arrowhead at the end, or null for none.</summary>
        public OfficeLineMarkerKind? EndArrow { get; set; }
    }
}
