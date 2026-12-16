namespace OfficeIMO.Visio.Diagrams {
    /// <summary>
    /// Grid dimensions used by <see cref="VisioBlockDiagramBuilder"/>. Visual styling is owned by
    /// <see cref="VisioStyleTheme"/>.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioBlockDiagramLayoutOptions {
        /// <summary>Default block width.</summary>
        public OfficeLength BlockWidth { get => OfficeLength.Inches(BlockWidthInches); set => BlockWidthInches = value.ToInches(); }

        internal double BlockWidthInches { get; set; } = 2.35;

        /// <summary>Default block height.</summary>
        public OfficeLength BlockHeight { get => OfficeLength.Inches(BlockHeightInches); set => BlockHeightInches = value.ToInches(); }

        internal double BlockHeightInches { get; set; } = 1.0;

        /// <summary>Default column gap.</summary>
        public OfficeLength ColumnGap { get => OfficeLength.Inches(ColumnGapInches); set => ColumnGapInches = value.ToInches(); }

        internal double ColumnGapInches { get; set; } = 1.1;

        /// <summary>Default row gap.</summary>
        public OfficeLength RowGap { get => OfficeLength.Inches(RowGapInches); set => RowGapInches = value.ToInches(); }

        internal double RowGapInches { get; set; } = 0.8;

        /// <summary>Creates a detached copy of these options.</summary>
        public VisioBlockDiagramLayoutOptions Clone() => new VisioBlockDiagramLayoutOptions {
            BlockWidth = BlockWidth,
            BlockHeight = BlockHeight,
            ColumnGap = ColumnGap,
            RowGap = RowGap
        };
    }
}
