using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Options for high-level diagram cleanup before saving or validating a Visio document.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioDiagramPolishOptions {
        /// <summary>Whether top-level shapes should be resized to fit their text.</summary>
        public bool ResizeShapesToText { get; set; }

        /// <summary>Whether connector label boxes should be resized to fit their text.</summary>
        public bool ResizeConnectorLabelsToText { get; set; } = true;

        /// <summary>Whether connector labels should be moved away from page edges, unrelated shapes, and other labels.</summary>
        public bool ResolveConnectorLabelOverlaps { get; set; } = true;

        /// <summary>Whether top-level shapes should be moved apart when their bounds overlap.</summary>
        public bool ResolveShapeOverlaps { get; set; }

        /// <summary>Whether deterministic connector routes should be nudged around unrelated shapes.</summary>
        public bool ResolveConnectorShapeIntersections { get; set; }

        /// <summary>Whether the page should be moved and optionally resized around the polished content.</summary>
        public bool FitToContent { get; set; } = true;

        /// <summary>Whether <see cref="VisioDocument"/> polish should include background pages.</summary>
        public bool IncludeBackgroundPages { get; set; }

        /// <summary>Whether page fitting should resize the page.</summary>
        public bool ResizePage { get; set; } = true;

        /// <summary>Horizontal content margin used by page fitting.</summary>
        public OfficeLength FitHorizontalMargin { get => OfficeLength.Inches(FitHorizontalMarginInches); set => FitHorizontalMarginInches = value.ToInches(); }

        internal double FitHorizontalMarginInches { get; set; } = 0.6D;

        /// <summary>Vertical content margin used by page fitting.</summary>
        public OfficeLength FitVerticalMargin { get => OfficeLength.Inches(FitVerticalMarginInches); set => FitVerticalMarginInches = value.ToInches(); }

        internal double FitVerticalMarginInches { get; set; } = 0.45D;

        /// <summary>Optional font used when resizing shape text boxes.</summary>
        public OfficeFontInfo? ShapeFontInfo { get; set; }

        /// <summary>Horizontal padding used when resizing shape text boxes.</summary>
        public OfficeLength ShapeHorizontalPadding { get => OfficeLength.Inches(ShapeHorizontalPaddingInches); set => ShapeHorizontalPaddingInches = value.ToInches(); }

        internal double ShapeHorizontalPaddingInches { get; set; } = 0.25D;

        /// <summary>Vertical padding used when resizing shape text boxes.</summary>
        public OfficeLength ShapeVerticalPadding { get => OfficeLength.Inches(ShapeVerticalPaddingInches); set => ShapeVerticalPaddingInches = value.ToInches(); }

        internal double ShapeVerticalPaddingInches { get; set; } = 0.14D;

        /// <summary>Minimum shape width used when resizing shape text boxes.</summary>
        public OfficeLength MinShapeWidth { get => OfficeLength.Inches(MinShapeWidthInches); set => MinShapeWidthInches = value.ToInches(); }

        internal double MinShapeWidthInches { get; set; } = 0.5D;

        /// <summary>Minimum shape height used when resizing shape text boxes.</summary>
        public OfficeLength MinShapeHeight { get => OfficeLength.Inches(MinShapeHeightInches); set => MinShapeHeightInches = value.ToInches(); }

        internal double MinShapeHeightInches { get; set; } = 0.3D;

        /// <summary>Optional font used when resizing connector label boxes.</summary>
        public OfficeFontInfo? ConnectorLabelFontInfo { get; set; }

        /// <summary>Horizontal padding used when resizing connector label boxes.</summary>
        public OfficeLength ConnectorLabelHorizontalPadding { get => OfficeLength.Inches(ConnectorLabelHorizontalPaddingInches); set => ConnectorLabelHorizontalPaddingInches = value.ToInches(); }

        internal double ConnectorLabelHorizontalPaddingInches { get; set; } = 0.12D;

        /// <summary>Vertical padding used when resizing connector label boxes.</summary>
        public OfficeLength ConnectorLabelVerticalPadding { get => OfficeLength.Inches(ConnectorLabelVerticalPaddingInches); set => ConnectorLabelVerticalPaddingInches = value.ToInches(); }

        internal double ConnectorLabelVerticalPaddingInches { get; set; } = 0.06D;

        /// <summary>Minimum connector label width.</summary>
        public OfficeLength MinConnectorLabelWidth { get => OfficeLength.Inches(MinConnectorLabelWidthInches); set => MinConnectorLabelWidthInches = value.ToInches(); }

        internal double MinConnectorLabelWidthInches { get; set; } = 0.45D;

        /// <summary>Minimum connector label height.</summary>
        public OfficeLength MinConnectorLabelHeight { get => OfficeLength.Inches(MinConnectorLabelHeightInches); set => MinConnectorLabelHeightInches = value.ToInches(); }

        internal double MinConnectorLabelHeightInches { get; set; } = 0.22D;

        /// <summary>Maximum connector label width used for word wrapping.</summary>
        public OfficeLength? MaxConnectorLabelWidth { get => MaxConnectorLabelWidthInches.HasValue ? OfficeLength.Inches(MaxConnectorLabelWidthInches.Value) : (OfficeLength?)null; set => MaxConnectorLabelWidthInches = value?.ToInches(); }

        internal double? MaxConnectorLabelWidthInches { get; set; } = 1.6D;

        /// <summary>Search step used when moving connector labels.</summary>
        public OfficeLength ConnectorLabelStep { get => OfficeLength.Inches(ConnectorLabelStepInches); set => ConnectorLabelStepInches = value.ToInches(); }

        internal double ConnectorLabelStepInches { get; set; } = 0.18D;

        /// <summary>Number of search rings to try when moving connector labels.</summary>
        public int ConnectorLabelMaxAttempts { get; set; } = 12;

        /// <summary>Connector path-position search step used when sliding labels along their connector path.</summary>
        public double ConnectorLabelPositionStep { get; set; } = 0.08D;

        /// <summary>Number of positive and negative connector path-position shifts to try when moving connector labels.</summary>
        public int ConnectorLabelMaxPositionShifts { get; set; } = 4;

        /// <summary>Number of deterministic whole-page connector label optimization passes.</summary>
        public int ConnectorLabelOptimizationPasses { get; set; } = 1;

        /// <summary>Padding added around obstacle shapes when rerouting connectors.</summary>
        public OfficeLength ConnectorRoutingObstaclePadding { get => OfficeLength.Inches(ConnectorRoutingObstaclePaddingInches); set => ConnectorRoutingObstaclePaddingInches = value.ToInches(); }

        internal double ConnectorRoutingObstaclePaddingInches { get; set; } = 0.15D;

        /// <summary>Number of positive and negative connector routing lanes to try on each axis.</summary>
        public int ConnectorRoutingMaxLanes { get; set; } = 12;

        /// <summary>Number of deterministic page-level connector routing optimization passes.</summary>
        public int ConnectorRoutingPageOptimizationPasses { get; set; } = 1;

        /// <summary>Whether connector routing should avoid unrelated Visio containers.</summary>
        public bool ConnectorRoutingAvoidContainers { get; set; }

        /// <summary>Whether connector routing should avoid unrelated background surfaces such as zones, subnets, and trust boundaries.</summary>
        public bool ConnectorRoutingAvoidBackgroundSurfaces { get; set; }

        /// <summary>Whether connector routing should avoid generated adornments such as zone captions.</summary>
        public bool ConnectorRoutingAvoidDiagramAdornments { get; set; }

        /// <summary>Whether connector routing should avoid unrelated child shapes inside groups.</summary>
        public bool ConnectorRoutingAvoidGroupChildren { get; set; }

        /// <summary>Whether connector routing should prefer lanes that reduce connector-to-connector crossings.</summary>
        public bool ConnectorRoutingAvoidConnectorCrossings { get; set; }

        /// <summary>Search step used when moving overlapping shapes.</summary>
        public OfficeLength ShapeOverlapStep { get => OfficeLength.Inches(ShapeOverlapStepInches); set => ShapeOverlapStepInches = value.ToInches(); }

        internal double ShapeOverlapStepInches { get; set; } = 0.25D;

        /// <summary>Number of search rings to try when moving overlapping shapes.</summary>
        public int ShapeOverlapMaxAttempts { get; set; } = 24;

        /// <summary>Whether container and background surface shapes should participate in shape overlap cleanup.</summary>
        public bool IncludeContainersInShapeOverlapResolution { get; set; }

        /// <summary>Whether connector labels should avoid unrelated shapes.</summary>
        public bool AvoidConnectorLabelShapeOverlaps { get; set; } = true;

        /// <summary>Whether connector labels should avoid labels that have already been placed.</summary>
        public bool AvoidConnectorLabelOverlaps { get; set; } = true;

        /// <summary>Whether connector labels should avoid unrelated connector paths.</summary>
        public bool AvoidConnectorLabelConnectorPathOverlaps { get; set; } = true;

        /// <summary>Whether connector labels should prefer common endpoint zones and avoid unrelated background zones.</summary>
        public bool PreferConnectorLabelsInsideEndpointZones { get; set; }
    }
}
