using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Reusable connector line and text style.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioConnectorStyle {
        /// <summary>Creates a connector style.</summary>
        /// <param name="strokeColor">Line color.</param>
        /// <param name="strokeWidth">Line width, or null for Visio's one-point default.</param>
        /// <param name="strokeDashStyle">Line dash style, or null for no line.</param>
        /// <param name="endArrow">Arrowhead at the end, or null to leave the connector's arrowhead unchanged.</param>
        public VisioConnectorStyle(Color strokeColor, OfficeLength? strokeWidth = null, OfficeStrokeDashStyle? strokeDashStyle = OfficeStrokeDashStyle.Solid,
            OfficeLineMarkerKind? endArrow = OfficeLineMarkerKind.Triangle)
            : this(strokeColor, strokeWidth.HasValue ? VisioStroke.ToWidthInches(strokeWidth.Value, nameof(strokeWidth)) : VisioShape.DefaultLineWeight,
                VisioStroke.FromDashStyle(strokeDashStyle, 0), endArrow) {
        }

        internal VisioConnectorStyle(Color lineColor, double lineWeight, int linePattern, OfficeLineMarkerKind? endArrow) {
            LineColor = lineColor;
            LineWeight = lineWeight;
            LinePattern = linePattern;
            EndArrow = endArrow;
        }

        internal Color LineColor { get => _lineColor; set => _lineColor = value.Resolve(OfficeTheme.Default); }
        private Color _lineColor;

        internal double LineWeight { get; set; }

        internal int LinePattern { get; set; }

        internal ConnectorKind? RoutingKind { get; set; }

        /// <summary>Line color.</summary>
        public Color StrokeColor { get => LineColor; set => LineColor = value; }

        /// <summary>Line width.</summary>
        public OfficeLength StrokeWidth { get => OfficeLength.Inches(LineWeight); set => LineWeight = VisioStroke.ToWidthInches(value, nameof(StrokeWidth)); }

        /// <summary>Line dash style, or null for no line.</summary>
        public OfficeStrokeDashStyle? StrokeDashStyle { get => VisioStroke.ToDashStyle(LinePattern); set => LinePattern = VisioStroke.FromDashStyle(value, LinePattern); }

        /// <summary>Arrowhead at the start, or null to leave the connector's arrowhead unchanged.</summary>
        public OfficeLineMarkerKind? StartArrow { get; set; }

        /// <summary>Arrowhead at the end, or null to leave the connector's arrowhead unchanged.</summary>
        public OfficeLineMarkerKind? EndArrow { get; set; }

        /// <summary>Line geometry, or null to leave the connector's geometry unchanged. Setting it turns off <see cref="DynamicRouting"/>.</summary>
        public OfficeConnectorKind? Kind {
            get => RoutingKind switch {
                null => null,
                ConnectorKind.RightAngle => OfficeConnectorKind.Elbow,
                ConnectorKind.Curved => OfficeConnectorKind.Curved,
                _ => OfficeConnectorKind.Straight
            };
            set => RoutingKind = value switch {
                null => null,
                OfficeConnectorKind.Elbow => ConnectorKind.RightAngle,
                OfficeConnectorKind.Curved => ConnectorKind.Curved,
                OfficeConnectorKind.Straight => ConnectorKind.Straight,
                _ => throw new ArgumentOutOfRangeException(nameof(value))
            };
        }

        /// <summary>Whether styled connectors use Visio's dynamic routing.</summary>
        public bool DynamicRouting {
            get => RoutingKind == ConnectorKind.Dynamic;
            set {
                if (value) RoutingKind = ConnectorKind.Dynamic;
                else if (RoutingKind == ConnectorKind.Dynamic) RoutingKind = null;
            }
        }

        /// <summary>Optional connector label text style.</summary>
        public VisioTextStyle? TextStyle { get; set; }

        /// <summary>Creates an independent copy of the style.</summary>
        public VisioConnectorStyle Clone() {
            return new VisioConnectorStyle(LineColor, LineWeight, LinePattern, EndArrow) {
                StartArrow = StartArrow,
                RoutingKind = RoutingKind,
                TextStyle = TextStyle?.Clone()
            };
        }

        /// <summary>Applies the style to a connector.</summary>
        /// <param name="connector">Connector to style.</param>
        public void ApplyTo(VisioConnector connector) {
            ArgumentNullException.ThrowIfNull(connector);

            connector.LineColor = LineColor;
            connector.LineWeight = LineWeight;
            connector.LinePattern = LinePattern;
            if (StartArrow.HasValue) {
                connector.StartArrow = StartArrow.Value;
            }

            if (EndArrow.HasValue) {
                connector.EndArrow = EndArrow.Value;
            }

            if (RoutingKind.HasValue) {
                connector.RoutingKind = RoutingKind.Value;
            }

            if (TextStyle != null) {
                connector.TextStyle = TextStyle.Clone();
            }
        }
    }
}
