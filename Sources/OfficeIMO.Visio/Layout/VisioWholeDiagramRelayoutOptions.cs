namespace OfficeIMO.Visio {
    /// <summary>Options for deterministic topology-aware relayout of an imported page.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioWholeDiagramRelayoutOptions {
        /// <summary>Horizontal distance between topology layers.</summary>
        public OfficeLength LayerSpacing { get => OfficeLength.Inches(LayerSpacingInches); set => LayerSpacingInches = value.ToInches(); }

        internal double LayerSpacingInches { get; set; } = 2.0D;

        /// <summary>Vertical distance between shapes in one layer.</summary>
        public OfficeLength NodeSpacing { get => OfficeLength.Inches(NodeSpacingInches); set => NodeSpacingInches = value.ToInches(); }

        internal double NodeSpacingInches { get; set; } = 0.65D;

        /// <summary>Whether the primary flow should run from left to right.</summary>
        public bool LeftToRight { get; set; } = true;

        /// <summary>Whether containers and background surfaces may be moved.</summary>
        public bool IncludeContainers { get; set; }

        /// <summary>Whether grouped shapes may be moved as top-level nodes.</summary>
        public bool IncludeGroups { get; set; } = true;

        /// <summary>Whether connectors between moved shapes should be rerouted.</summary>
        public bool RouteConnectors { get; set; } = true;

        /// <summary>Whether the existing polish and resize-to-content pass runs afterward.</summary>
        public bool PolishAfterLayout { get; set; } = true;

        /// <summary>Polish options used after layout.</summary>
        public VisioDiagramPolishOptions PolishOptions { get; set; } = new VisioDiagramPolishOptions {
            ResolveShapeOverlaps = true,
            ResolveConnectorShapeIntersections = true,
            ConnectorRoutingAvoidContainers = true,
            ConnectorRoutingAvoidBackgroundSurfaces = true,
            ConnectorRoutingAvoidDiagramAdornments = true
        };
    }
}
