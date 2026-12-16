namespace OfficeIMO.Visio {
    /// <summary>
    /// Options controlling how shapes and internal connectors are duplicated on a Visio page.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioShapeDuplicationOptions {
        /// <summary>
        /// Horizontal offset for duplicated top-level shapes and page-coordinate connector points. Defaults to 0.35 inch to the right.
        /// </summary>
        public OfficeLength OffsetX { get => OfficeLength.Inches(OffsetXInches); set => OffsetXInches = value.ToInches(); }

        /// <summary>
        /// Vertical offset for duplicated top-level shapes and page-coordinate connector points, positive upwards as Visio measures
        /// the page. Defaults to 0.35 inch downwards.
        /// </summary>
        public OfficeLength OffsetY { get => OfficeLength.Inches(OffsetYInches); set => OffsetYInches = value.ToInches(); }

        internal double OffsetXInches { get; set; } = 0.35D;

        internal double OffsetYInches { get; set; } = -0.35D;

        /// <summary>
        /// Whether connectors whose attached shapes are all duplicated should also be copied, including partial connectors.
        /// </summary>
        public bool IncludeInternalConnectors { get; set; } = true;

        /// <summary>
        /// Optional suffix applied to duplicated shape identifiers. Collisions receive a numeric suffix automatically.
        /// </summary>
        public string? IdSuffix { get; set; }

        /// <summary>
        /// Optional suffix applied to duplicated connector identifiers. When omitted, <see cref="IdSuffix"/> is used.
        /// </summary>
        public string? ConnectorIdSuffix { get; set; }

        /// <summary>
        /// Optional factory that returns the preferred identifier for each duplicated shape.
        /// </summary>
        public Func<VisioShape, string?>? ShapeIdFactory { get; set; }

        /// <summary>
        /// Optional factory that returns the preferred identifier for each duplicated internal connector.
        /// </summary>
        public Func<VisioConnector, string?>? ConnectorIdFactory { get; set; }
    }
}
