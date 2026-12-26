using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    public sealed partial class VisioConnector {
        /// <summary>Shape the connector starts at, or null when the start is a free page point.</summary>
        public VisioShape? StartShape => From;

        /// <summary>Shape the connector ends at, or null when the end is a free page point.</summary>
        public VisioShape? EndShape => To;

        /// <summary>Connection point on the start shape. Null selects automatic attachment.</summary>
        public VisioConnectionPoint? StartConnectionPoint { get => FromConnectionPoint; set => FromConnectionPoint = value; }

        /// <summary>Connection point on the end shape. Null selects automatic attachment.</summary>
        public VisioConnectionPoint? EndConnectionPoint { get => ToConnectionPoint; set => ToConnectionPoint = value; }

        /// <summary>
        /// Line geometry between the endpoints. Setting it turns off <see cref="DynamicRouting"/>. While dynamic routing is on, this
        /// reads <see cref="OfficeConnectorKind.Straight"/>.
        /// </summary>
        public OfficeConnectorKind Kind {
            get => RoutingKind switch {
                ConnectorKind.RightAngle => OfficeConnectorKind.Elbow,
                ConnectorKind.Curved => OfficeConnectorKind.Curved,
                _ => OfficeConnectorKind.Straight
            };
            set => RoutingKind = value switch {
                OfficeConnectorKind.Straight => ConnectorKind.Straight,
                OfficeConnectorKind.Elbow => ConnectorKind.RightAngle,
                OfficeConnectorKind.Curved => ConnectorKind.Curved,
                _ => throw new ArgumentOutOfRangeException(nameof(value))
            };
        }

        /// <summary>
        /// Whether Visio routes the connector as its dynamic connector, rerouting it when the shapes move. New connectors between
        /// shapes use dynamic routing; free connectors do not.
        /// </summary>
        public bool DynamicRouting {
            get => RoutingKind == ConnectorKind.Dynamic;
            set {
                if (value) RoutingKind = ConnectorKind.Dynamic;
                else if (RoutingKind == ConnectorKind.Dynamic) RoutingKind = ConnectorKind.Straight;
            }
        }

        /// <summary>Arrowhead at the start. Null leaves it to the connector's master, style and theme; <see cref="OfficeLineMarkerKind.None"/> draws none.</summary>
        public OfficeLineMarkerKind? StartArrow { get => VisioStroke.ToMarkerKind(BeginArrowCode ?? InheritedBeginArrowCode); set => BeginArrowCode = VisioStroke.FromMarkerKind(value, BeginArrowCode); }

        /// <summary>Arrowhead at the end. Null leaves it to the connector's master, style and theme; <see cref="OfficeLineMarkerKind.None"/> draws none.</summary>
        public OfficeLineMarkerKind? EndArrow { get => VisioStroke.ToMarkerKind(EndArrowCode ?? InheritedEndArrowCode); set => EndArrowCode = VisioStroke.FromMarkerKind(value, EndArrowCode); }

        /// <summary>Line color.</summary>
        public OfficeColor StrokeColor { get => LineColor; set => LineColor = value; }

        /// <summary>Line width.</summary>
        public OfficeLength StrokeWidth { get => OfficeLength.Inches(LineWeight); set => LineWeight = VisioStroke.ToWidthInches(value, nameof(StrokeWidth)); }

        /// <summary>
        /// Line dash style, or null when the connector draws no line. Visio line patterns without a shared equivalent read as the
        /// nearest style; <see cref="NativeLinePattern"/> keeps the exact native value.
        /// </summary>
        public OfficeStrokeDashStyle? StrokeDashStyle { get => VisioStroke.ToDashStyle(LinePattern); set => LinePattern = VisioStroke.FromDashStyle(value, LinePattern); }

        /// <summary>Native Visio <c>LinePattern</c> value (0 = no line, 1 = solid, 2 to 23 = Visio's dash patterns).</summary>
        [PowerForge.Fluent.NoFluent]
        public int NativeLinePattern { get => LinePattern; set => LinePattern = VisioStroke.ValidateLinePattern(value, nameof(NativeLinePattern)); }

        /// <summary>Horizontal page position of the start, measured from the page's left edge.</summary>
        [PowerForge.Fluent.NoFluent]
        public OfficeLength StartX { get => OfficeLength.Inches(StartPoint.X); set => StartPoint = new OfficePoint(value.ToInches(), StartPoint.Y); }

        /// <summary>Vertical page position of the start, measured up from the page's bottom edge as Visio does.</summary>
        [PowerForge.Fluent.NoFluent]
        public OfficeLength StartY { get => OfficeLength.Inches(StartPoint.Y); set => StartPoint = new OfficePoint(StartPoint.X, value.ToInches()); }

        /// <summary>Horizontal page position of the end, measured from the page's left edge.</summary>
        [PowerForge.Fluent.NoFluent]
        public OfficeLength EndX { get => OfficeLength.Inches(EndPoint.X); set => EndPoint = new OfficePoint(value.ToInches(), EndPoint.Y); }

        /// <summary>Vertical page position of the end, measured up from the page's bottom edge as Visio does.</summary>
        [PowerForge.Fluent.NoFluent]
        public OfficeLength EndY { get => OfficeLength.Inches(EndPoint.Y); set => EndPoint = new OfficePoint(EndPoint.X, value.ToInches()); }

        /// <summary>Moves the start to a free page point, detaching it from its shape.</summary>
        /// <param name="x">Horizontal position from the page's left edge.</param>
        /// <param name="y">Vertical position up from the page's bottom edge.</param>
        public VisioConnector Start(OfficeLength x, OfficeLength y) { StartPoint = new OfficePoint(x.ToInches(), y.ToInches()); return this; }

        /// <summary>Moves the end to a free page point, detaching it from its shape.</summary>
        /// <param name="x">Horizontal position from the page's left edge.</param>
        /// <param name="y">Vertical position up from the page's bottom edge.</param>
        public VisioConnector End(OfficeLength x, OfficeLength y) { EndPoint = new OfficePoint(x.ToInches(), y.ToInches()); return this; }
    }
}
