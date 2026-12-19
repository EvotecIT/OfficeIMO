using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Options used when creating an OfficeIMO-authored Visio container shape.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioContainerOptions {
        /// <summary>
        /// Outer margin around member shapes.
        /// </summary>
        public OfficeLength Margin { get => OfficeLength.Inches(MarginInches); set => MarginInches = value.ToInches(); }

        internal double MarginInches { get; set; } = 0.25D;

        /// <summary>
        /// Additional space reserved for the container heading.
        /// </summary>
        public OfficeLength HeadingHeight { get => OfficeLength.Inches(HeadingHeightInches); set => HeadingHeightInches = value.ToInches(); }

        internal double HeadingHeightInches { get; set; } = 0.35D;

        /// <summary>
        /// Whether Visio may resize the container around members.
        /// </summary>
        public bool AutoResize { get; set; } = true;

        /// <summary>
        /// Whether the container is locked.
        /// </summary>
        public bool Locked { get; set; }

        /// <summary>
        /// Whether Visio should suppress selection highlighting for this container.
        /// </summary>
        public bool NoHighlight { get; set; }

        /// <summary>
        /// Whether Visio should suppress container ribbon UI for this container.
        /// </summary>
        public bool NoRibbon { get; set; }

        /// <summary>
        /// Native Visio container style identifier written to the container metadata.
        /// </summary>
        public int ContainerStyle { get; set; } = 1;

        /// <summary>
        /// Native Visio container heading style identifier written to the container metadata.
        /// </summary>
        public int HeadingStyle { get; set; } = 1;

        /// <summary>
        /// Fill color used for the generated container background.
        /// </summary>
        public Color FillColor { get => _fillColor; set => _fillColor = value.Resolve(OfficeTheme.Default); }
        private Color _fillColor = Color.FromRgb(218, 242, 252);

        /// <summary>
        /// Border color used for the generated container background.
        /// </summary>
        public Color StrokeColor { get => LineColor; set => LineColor = value; }

        /// <summary>
        /// Border width. Defaults to 0.014 inch.
        /// </summary>
        public OfficeLength StrokeWidth { get => OfficeLength.Inches(LineWeight); set => LineWeight = VisioStroke.ToWidthInches(value, nameof(StrokeWidth)); }

        internal Color LineColor { get => _lineColor; set => _lineColor = value.Resolve(OfficeTheme.Default); }
        private Color _lineColor = Color.FromRgb(91, 155, 213);

        internal double LineWeight { get; set; } = 0.014D;

        /// <summary>
        /// Optional reusable visual style to apply to the container shape.
        /// When set, this overrides <see cref="FillColor"/>, <see cref="StrokeColor"/>, and related line/fill settings.
        /// </summary>
        [PowerForge.Fluent.NoFluent]
        public VisioShapeStyle? ShapeStyle { get; set; }

        [PowerForge.Fluent.FluentMutator]
        internal void SetShapeStyle(VisioShapeStyle? value) => ShapeStyle = value;

        /// <summary>
        /// Optional reusable text style to apply to the container heading.
        /// </summary>
        public VisioTextStyle? TextStyle { get; set; }
    }
}
