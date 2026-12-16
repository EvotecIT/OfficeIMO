namespace OfficeIMO.Visio {
    /// <summary>
    /// Options for deterministic connector routing around diagram obstacles.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioConnectorRoutingOptions {
        /// <summary>Padding added around each obstacle while testing route intersections.</summary>
        public OfficeLength Padding { get => OfficeLength.Inches(PaddingInches); set => PaddingInches = value.ToInches(); }

        internal double PaddingInches { get; set; } = 0.15D;

        /// <summary>Number of positive and negative routing lanes to try on each axis.</summary>
        public int MaxLanes { get; set; } = 12;

        /// <summary>Whether Visio container shapes should be treated as route obstacles unless they contain the connector endpoints.</summary>
        public bool IncludeContainers { get; set; }

        /// <summary>Whether background surfaces such as zones, subnets, and trust boundaries should be treated as route obstacles unless they contain the connector endpoints.</summary>
        public bool IncludeBackgroundSurfaces { get; set; }

        /// <summary>Whether generated adornments such as zone captions should be treated as route obstacles.</summary>
        public bool IncludeDiagramAdornments { get; set; }

        /// <summary>Whether nested group children under supplied obstacle shapes should also be treated as route obstacles.</summary>
        public bool IncludeGroupChildren { get; set; }

        /// <summary>Whether candidate routes should prefer lanes that reduce crossings with reference connectors.</summary>
        public bool AvoidConnectorCrossings { get; set; }

        /// <summary>Number of deterministic page-level optimization passes used when rerouting connectors.</summary>
        public int PageOptimizationPasses { get; set; } = 1;

        /// <summary>Connectors used as crossing references when <see cref="AvoidConnectorCrossings"/> is enabled.</summary>
        public IEnumerable<VisioConnector>? ConnectorCrossingReferences { get; set; }

        /// <summary>
        /// Creates a detached copy of the options.
        /// </summary>
        public VisioConnectorRoutingOptions Clone() {
            return new VisioConnectorRoutingOptions {
                PaddingInches = PaddingInches,
                MaxLanes = MaxLanes,
                IncludeContainers = IncludeContainers,
                IncludeBackgroundSurfaces = IncludeBackgroundSurfaces,
                IncludeDiagramAdornments = IncludeDiagramAdornments,
                IncludeGroupChildren = IncludeGroupChildren,
                AvoidConnectorCrossings = AvoidConnectorCrossings,
                PageOptimizationPasses = PageOptimizationPasses,
                ConnectorCrossingReferences = ConnectorCrossingReferences
            };
        }
    }
}
