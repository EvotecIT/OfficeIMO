namespace OfficeIMO.Visio.Diagrams {
    /// <summary>
    /// Layout dimensions used by <see cref="VisioFlowchartBuilder"/>. Visual styling is owned by
    /// <see cref="VisioStyleTheme"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioFlowchartLayoutOptions {
        /// <summary>Default process width.</summary>
        public OfficeLength ProcessWidth { get => OfficeLength.Inches(ProcessWidthInches); set => ProcessWidthInches = value.ToInches(); }

        internal double ProcessWidthInches { get; set; } = 2.35;

        /// <summary>Default process height.</summary>
        public OfficeLength ProcessHeight { get => OfficeLength.Inches(ProcessHeightInches); set => ProcessHeightInches = value.ToInches(); }

        internal double ProcessHeightInches { get; set; } = 1.05;

        /// <summary>Default decision width.</summary>
        public OfficeLength DecisionWidth { get => OfficeLength.Inches(DecisionWidthInches); set => DecisionWidthInches = value.ToInches(); }

        internal double DecisionWidthInches { get; set; } = 2.35;

        /// <summary>Default decision height.</summary>
        public OfficeLength DecisionHeight { get => OfficeLength.Inches(DecisionHeightInches); set => DecisionHeightInches = value.ToInches(); }

        internal double DecisionHeightInches { get; set; } = 1.45;

        /// <summary>Default terminator width.</summary>
        public OfficeLength TerminatorWidth { get => OfficeLength.Inches(TerminatorWidthInches); set => TerminatorWidthInches = value.ToInches(); }

        internal double TerminatorWidthInches { get; set; } = 2.35;

        /// <summary>Default terminator height.</summary>
        public OfficeLength TerminatorHeight { get => OfficeLength.Inches(TerminatorHeightInches); set => TerminatorHeightInches = value.ToInches(); }

        internal double TerminatorHeightInches { get; set; } = 0.9;

        /// <summary>Default continuation marker diameter.</summary>
        public OfficeLength MarkerDiameter { get => OfficeLength.Inches(MarkerDiameterInches); set => MarkerDiameterInches = value.ToInches(); }

        internal double MarkerDiameterInches { get; set; } = 0.55;

        /// <summary>Creates a detached copy of these options.</summary>
        public VisioFlowchartLayoutOptions Clone() => new VisioFlowchartLayoutOptions {
            ProcessWidth = ProcessWidth,
            ProcessHeight = ProcessHeight,
            DecisionWidth = DecisionWidth,
            DecisionHeight = DecisionHeight,
            TerminatorWidth = TerminatorWidth,
            TerminatorHeight = TerminatorHeight,
            MarkerDiameter = MarkerDiameter
        };
    }
}
