namespace OfficeIMO.Visio {
    /// <summary>
    /// Absolute page coordinate used as a connector routing waypoint.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioConnectorWaypoint {
        /// <summary>
        /// Initializes a new connector waypoint.
        /// </summary>
        /// <param name="x">Page X coordinate.</param>
        /// <param name="y">Page Y coordinate.</param>
        public VisioConnectorWaypoint(OfficeLength x, OfficeLength y) : this(x.ToInches(), y.ToInches()) {
        }

        internal VisioConnectorWaypoint(double x, double y) {
            XInches = x;
            YInches = y;
        }

        /// <summary>Page X coordinate.</summary>
        public OfficeLength X { get => OfficeLength.Inches(XInches); set => XInches = value.ToInches(); }

        internal double XInches { get; set; }

        /// <summary>Page Y coordinate.</summary>
        public OfficeLength Y { get => OfficeLength.Inches(YInches); set => YInches = value.ToInches(); }

        internal double YInches { get; set; }

        /// <summary>
        /// Creates a waypoint at the specified page coordinate.
        /// </summary>
        /// <param name="x">Page X coordinate.</param>
        /// <param name="y">Page Y coordinate.</param>
        public static VisioConnectorWaypoint At(OfficeLength x, OfficeLength y) {
            return new VisioConnectorWaypoint(x, y);
        }

        /// <inheritdoc />
        public override string ToString() {
            return FormattableString.Invariant($"{XInches},{YInches}");
        }
    }
}
