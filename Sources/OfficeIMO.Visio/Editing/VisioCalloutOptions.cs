using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Options for creating an OfficeIMO callout shape and leader connector.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioCalloutOptions {
        /// <summary>
        /// Width of the callout shape. Defaults to 2.2 inches.
        /// </summary>
        public OfficeLength Width { get => OfficeLength.Inches(WidthInches); set => WidthInches = value.ToInches(); }

        internal double WidthInches { get; set; } = 2.2D;

        /// <summary>
        /// Height of the callout shape. Defaults to 0.75 inches.
        /// </summary>
        public OfficeLength Height { get => OfficeLength.Inches(HeightInches); set => HeightInches = value.ToInches(); }

        internal double HeightInches { get; set; } = 0.75D;

        /// <summary>
        /// Optional page layer for the callout shape and leader connector. Set to null or empty to skip layer assignment.
        /// </summary>
        public string? LayerName { get; set; } = "Annotations";

        /// <summary>
        /// Preferred side on the target shape. Auto chooses the side nearest the callout.
        /// </summary>
        public VisioSide TargetSide { get; set; } = VisioSide.Auto;

        /// <summary>
        /// Preferred side on the callout shape. Auto chooses the side facing the target.
        /// </summary>
        public VisioSide CalloutSide { get; set; } = VisioSide.Auto;

        /// <summary>
        /// Line geometry of the callout leader. Defaults to <see cref="OfficeIMO.Drawing.OfficeConnectorKind.Elbow"/>.
        /// </summary>
        public OfficeIMO.Drawing.OfficeConnectorKind LeaderKind { get; set; } = OfficeIMO.Drawing.OfficeConnectorKind.Elbow;

        /// <summary>
        /// Whether to generate explicit orthogonal waypoints for right-angle leaders.
        /// </summary>
        public bool RouteLeader { get; set; } = true;

        /// <summary>
        /// Optional offset for the generated leader routing lane.
        /// </summary>
        public OfficeLength RouteOffset { get => OfficeLength.Inches(RouteOffsetInches); set => RouteOffsetInches = value.ToInches(); }

        internal double RouteOffsetInches { get; set; }

        /// <summary>
        /// Optional style for the callout shape. When null, a warm annotation style is used.
        /// </summary>
        [PowerForge.Fluent.NoFluent]
        public VisioShapeStyle? ShapeStyle { get; set; }

        [PowerForge.Fluent.FluentMutator]
        internal void SetShapeStyle(VisioShapeStyle? value) => ShapeStyle = value;

        /// <summary>
        /// Optional style for the leader connector. When null, a dashed annotation leader is used.
        /// </summary>
        [PowerForge.Fluent.NoFluent]
        public VisioConnectorStyle? LeaderStyle { get; set; }

        [PowerForge.Fluent.FluentMutator]
        internal void SetLeaderStyle(VisioConnectorStyle? value) => LeaderStyle = value;

        internal VisioShapeStyle GetShapeStyle() {
            return ShapeStyle ?? new VisioShapeStyle(Color.FromRgb(255, 248, 225), Color.FromRgb(166, 124, 0), 0.014D);
        }

        internal VisioConnectorStyle GetLeaderStyle() {
            return LeaderStyle ?? new VisioConnectorStyle(Color.FromRgb(166, 124, 0), 0.012D, 2, OfficeLineMarkerKind.None) {
                Kind = LeaderKind
            };
        }
    }
}
