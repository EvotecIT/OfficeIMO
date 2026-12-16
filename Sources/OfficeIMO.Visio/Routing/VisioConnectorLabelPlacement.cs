namespace OfficeIMO.Visio {
    /// <summary>
    /// Controls where connector text is placed. Coordinates, offsets and dimensions are
    /// drawing lengths; image export applies the page's drawing scale.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioConnectorLabelPlacement {
        /// <summary>
        /// Initializes label placement at the center of the connector.
        /// </summary>
        public VisioConnectorLabelPlacement() {
        }

        /// <summary>
        /// Initializes label placement along a connector path.
        /// </summary>
        /// <param name="position">Position along the connector path, from 0.0 to 1.0.</param>
        /// <param name="offsetX">Horizontal page-coordinate offset. Defaults to zero.</param>
        /// <param name="offsetY">Vertical page-coordinate offset. Defaults to zero.</param>
        public VisioConnectorLabelPlacement(double position, OfficeLength? offsetX = null, OfficeLength? offsetY = null)
            : this(position, offsetX?.ToInches() ?? 0D, offsetY?.ToInches() ?? 0D) {
        }

        internal VisioConnectorLabelPlacement(double position, double offsetXInches, double offsetYInches) {
            Position = position;
            OffsetXInches = offsetXInches;
            OffsetYInches = offsetYInches;
        }

        /// <summary>Position along the connector path, from 0.0 to 1.0.</summary>
        public double Position { get; set; } = 0.5D;

        /// <summary>Horizontal page-coordinate offset.</summary>
        public OfficeLength OffsetX { get => OfficeLength.Inches(OffsetXInches); set => OffsetXInches = value.ToInches(); }

        internal double OffsetXInches { get; set; }

        /// <summary>Vertical page-coordinate offset.</summary>
        public OfficeLength OffsetY { get => OfficeLength.Inches(OffsetYInches); set => OffsetYInches = value.ToInches(); }

        internal double OffsetYInches { get; set; }

        /// <summary>Label text box width.</summary>
        public OfficeLength Width { get => OfficeLength.Inches(WidthInches); set => WidthInches = value.ToInches(); }

        internal double WidthInches { get; set; } = 1.25D;

        /// <summary>Label text box height.</summary>
        public OfficeLength Height { get => OfficeLength.Inches(HeightInches); set => HeightInches = value.ToInches(); }

        internal double HeightInches { get; set; } = 0.3D;

        /// <summary>Absolute page X coordinate for labels placed with <see cref="At(OfficeLength, OfficeLength, OfficeLength?, OfficeLength?)"/>.</summary>
        public OfficeLength? PinX {
            get => AbsolutePinX.HasValue ? OfficeLength.Inches(AbsolutePinX.Value) : (OfficeLength?)null;
            set { AbsolutePinX = value?.ToInches(); SelectExplicitAnchor(); }
        }

        /// <summary>Absolute page Y coordinate for labels placed with <see cref="At(OfficeLength, OfficeLength, OfficeLength?, OfficeLength?)"/>.</summary>
        public OfficeLength? PinY {
            get => AbsolutePinY.HasValue ? OfficeLength.Inches(AbsolutePinY.Value) : (OfficeLength?)null;
            set { AbsolutePinY = value?.ToInches(); SelectExplicitAnchor(); }
        }

        internal VisioConnectorLabelAnchorKind AnchorKind { get; set; }
        internal VisioConnectorNativeTextFrame? NativeFrame { get; set; }
        internal bool KeepPageAngle { get; set; }

        // Dimension measurements may be made after the native connector has already scaled.
        internal double NativeDimensionScale { get; set; } = 1D;

        internal double? AbsolutePinX { get; set; }

        internal double? AbsolutePinY { get; set; }

        internal double? LocPinX { get; set; }

        internal double? LocPinY { get; set; }

        /// <summary>
        /// Creates placement along the connector path.
        /// </summary>
        /// <param name="position">Position along the connector path, from 0.0 to 1.0.</param>
        /// <param name="offsetX">Horizontal page-coordinate offset. Defaults to zero.</param>
        /// <param name="offsetY">Vertical page-coordinate offset. Defaults to zero.</param>
        /// <param name="width">Label text box width. Defaults to 1.25 inches.</param>
        /// <param name="height">Label text box height. Defaults to 0.3 inch.</param>
        public static VisioConnectorLabelPlacement Along(double position, OfficeLength? offsetX = null, OfficeLength? offsetY = null, OfficeLength? width = null, OfficeLength? height = null) {
            return AlongInches(position, offsetX?.ToInches() ?? 0D, offsetY?.ToInches() ?? 0D, width?.ToInches() ?? 1.25D, height?.ToInches() ?? 0.3D);
        }

        internal static VisioConnectorLabelPlacement AlongInches(double position, double offsetX = 0D, double offsetY = 0D, double width = 1.25D, double height = 0.3D) {
            return new VisioConnectorLabelPlacement(position, offsetX, offsetY) {
                WidthInches = width,
                HeightInches = height
            };
        }

        /// <summary>
        /// Creates placement at an absolute page coordinate.
        /// </summary>
        /// <param name="pinX">Text pin X coordinate.</param>
        /// <param name="pinY">Text pin Y coordinate.</param>
        /// <param name="width">Label text box width. Defaults to 1.25 inches.</param>
        /// <param name="height">Label text box height. Defaults to 0.3 inch.</param>
        public static VisioConnectorLabelPlacement At(OfficeLength pinX, OfficeLength pinY, OfficeLength? width = null, OfficeLength? height = null) {
            return AtInches(pinX.ToInches(), pinY.ToInches(), width?.ToInches() ?? 1.25D, height?.ToInches() ?? 0.3D);
        }

        internal static VisioConnectorLabelPlacement AtInches(double pinX, double pinY, double width = 1.25D, double height = 0.3D) {
            return new VisioConnectorLabelPlacement {
                AbsolutePinX = pinX,
                AbsolutePinY = pinY,
                AnchorKind = VisioConnectorLabelAnchorKind.Page,
                WidthInches = width,
                HeightInches = height
            };
        }

        /// <summary>
        /// Creates a detached copy of the placement.
        /// </summary>
        public VisioConnectorLabelPlacement Clone() {
            return new VisioConnectorLabelPlacement {
                Position = Position,
                OffsetXInches = OffsetXInches,
                OffsetYInches = OffsetYInches,
                WidthInches = WidthInches,
                HeightInches = HeightInches,
                AbsolutePinX = AbsolutePinX,
                AbsolutePinY = AbsolutePinY,
                AnchorKind = AnchorKind,
                NativeFrame = NativeFrame,
                KeepPageAngle = KeepPageAngle,
                NativeDimensionScale = NativeDimensionScale,
                LocPinX = LocPinX,
                LocPinY = LocPinY
            };
        }

        internal void SetAbsolutePin(double? x, double? y) {
            AbsolutePinX = x;
            AbsolutePinY = y;
        }

        private void SelectExplicitAnchor() {
            AnchorKind = AbsolutePinX.HasValue && AbsolutePinY.HasValue
                ? VisioConnectorLabelAnchorKind.Page : VisioConnectorLabelAnchorKind.Path;
            NativeFrame = null;
            KeepPageAngle = false;
        }

        internal double GetLocPinX() {
            return LocPinX ?? WidthInches / 2D;
        }

        internal double GetLocPinY() {
            return LocPinY ?? HeightInches / 2D;
        }

        internal static double ClampPosition(double position) {
            if (double.IsNaN(position)) {
                return 0.5D;
            }

            return Math.Max(0D, Math.Min(1D, position));
        }
    }
}
