using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Reusable shape fill, outline and text style.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class VisioShapeStyle {
        /// <summary>Creates a shape style.</summary>
        /// <param name="fillColor">Fill color.</param>
        /// <param name="strokeColor">Outline color.</param>
        /// <param name="strokeWidth">Outline width, or null for Visio's one-point default.</param>
        /// <param name="strokeDashStyle">Outline dash style, or null for no outline.</param>
        /// <param name="fillPattern">Native Visio fill pattern (0 = none, 1 = solid).</param>
        public VisioShapeStyle(Color fillColor, Color strokeColor, OfficeLength? strokeWidth = null, OfficeStrokeDashStyle? strokeDashStyle = OfficeStrokeDashStyle.Solid, int fillPattern = 1)
            : this(fillColor, strokeColor, strokeWidth.HasValue ? VisioStroke.ToWidthInches(strokeWidth.Value, nameof(strokeWidth)) : VisioShape.DefaultLineWeight,
                VisioStroke.FromDashStyle(strokeDashStyle, 0), fillPattern) {
        }

        internal VisioShapeStyle(Color fillColor, Color lineColor, double lineWeight, int linePattern = 1, int fillPattern = 1) {
            FillColor = fillColor;
            LineColor = lineColor;
            LineWeight = lineWeight;
            LinePattern = linePattern;
            FillPattern = fillPattern;
        }

        /// <summary>Fill color.</summary>
        public Color FillColor { get => _fillColor; set => _fillColor = value.Resolve(OfficeTheme.Default); }
        private Color _fillColor;

        internal Color LineColor { get => _lineColor; set => _lineColor = value.Resolve(OfficeTheme.Default); }
        private Color _lineColor;

        internal double LineWeight { get; set; }

        internal int LinePattern { get; set; }

        /// <summary>Outline color.</summary>
        public Color StrokeColor { get => LineColor; set => LineColor = value; }

        /// <summary>Outline width.</summary>
        public OfficeLength StrokeWidth { get => OfficeLength.Inches(LineWeight); set => LineWeight = VisioStroke.ToWidthInches(value, nameof(StrokeWidth)); }

        /// <summary>Outline dash style, or null for no outline.</summary>
        public OfficeStrokeDashStyle? StrokeDashStyle { get => VisioStroke.ToDashStyle(LinePattern); set => LinePattern = VisioStroke.FromDashStyle(value, LinePattern); }

        /// <summary>Native Visio fill pattern (0 = none, 1 = solid).</summary>
        public int FillPattern { get; set; }

        /// <summary>Optional text style.</summary>
        public VisioTextStyle? TextStyle { get; set; }

        /// <summary>Creates an independent copy of the style.</summary>
        public VisioShapeStyle Clone() {
            return new VisioShapeStyle(FillColor, LineColor, LineWeight, LinePattern, FillPattern) {
                TextStyle = TextStyle?.Clone()
            };
        }

        /// <summary>Applies the style to a shape.</summary>
        /// <param name="shape">Shape to style.</param>
        public void ApplyTo(VisioShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            shape.FillColor = FillColor;
            shape.LineColor = LineColor;
            shape.LineWeight = LineWeight;
            shape.LinePattern = LinePattern;
            shape.FillPattern = FillPattern;
            if (TextStyle != null) {
                shape.TextStyle = TextStyle.Clone();
            }
        }
    }
}
