namespace OfficeIMO.Visio.Diagrams {
    /// <summary>Explicit graph bounds on the page, with a center pin and bottom-up Y axis.</summary>
    public sealed class VisioGraphPlacement {
        /// <summary>Creates validated fixed bounds. Width and height must be positive.</summary>
        public VisioGraphPlacement(OfficeLength pinX, OfficeLength pinY, OfficeLength width, OfficeLength height) {
            if (width <= OfficeLength.Zero || height <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(width), "Bounds must have positive dimensions.");
            PinXInches = pinX.ToInches(); PinYInches = pinY.ToInches(); WidthInches = width.ToInches(); HeightInches = height.ToInches();
        }
        /// <summary>Gets the horizontal center.</summary>
        public OfficeLength PinX => OfficeLength.Inches(PinXInches);

        internal double PinXInches { get; }
        /// <summary>Gets the vertical center.</summary>
        public OfficeLength PinY => OfficeLength.Inches(PinYInches);

        internal double PinYInches { get; }
        /// <summary>Gets the width.</summary>
        public OfficeLength Width => OfficeLength.Inches(WidthInches);

        internal double WidthInches { get; }
        /// <summary>Gets the height.</summary>
        public OfficeLength Height => OfficeLength.Inches(HeightInches);

        internal double HeightInches { get; }
        internal static void RequireFinite(double value, string name) {
            if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(name);
        }
    }

    /// <summary>A complete fixed polyline in page coordinates, including both glued endpoints.</summary>
    public sealed class VisioGraphRoute {
        private readonly IReadOnlyList<(double X, double Y)> _points;
        /// <summary>Snapshots a finite route containing at least two points.</summary>
        public VisioGraphRoute(IEnumerable<VisioConnectorWaypoint> points) {
            ArgumentNullException.ThrowIfNull(points);
            _points = Array.AsReadOnly(points.Select(point => {
                if (point == null) throw new ArgumentException("Route points cannot be null.", nameof(points));
                VisioGraphPlacement.RequireFinite(point.XInches, nameof(points));
                VisioGraphPlacement.RequireFinite(point.YInches, nameof(points));
                return (point.XInches, point.YInches);
            }).ToArray());
            if (_points.Count < 2) throw new ArgumentException("A route requires both endpoints.", nameof(points));
        }
        /// <summary>Gets the immutable route snapshot, including both endpoints, in page coordinates.</summary>
        public IReadOnlyList<(OfficeLength X, OfficeLength Y)> Points => _points.Select(point => (OfficeLength.Inches(point.X), OfficeLength.Inches(point.Y))).ToList().AsReadOnly();

        internal IReadOnlyList<(double X, double Y)> PointsInches => _points;
    }
}
