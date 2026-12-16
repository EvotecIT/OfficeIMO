namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>Adds a preset shape to the paragraph and returns it.</summary>
        /// <param name="type">Preset geometry of the shape.</param>
        /// <param name="width">Shape width, or the end X coordinate of a VML line.</param>
        /// <param name="height">Shape height, or the end Y coordinate of a VML line.</param>
        /// <param name="options">Fill, outline, position and VML settings. DrawingML is written by default.</param>
        /// <exception cref="NotSupportedException">VML is requested for a preset VML cannot draw, or with a position.</exception>
        [PowerForge.Fluent.FluentScope]
        public WordShape AddShape(OfficePresetShapeType type, OfficeLength width, OfficeLength height, WordShapeOptions? options = null) {
            WordShape shape;
            if (options?.Vml == true) {
                if (options.Left.HasValue || options.Top.HasValue)
                    throw new NotSupportedException("VML shapes cannot be positioned; leave Left and Top unset or use DrawingML.");
                OfficeColor fill = options.FillColor ?? OfficeColor.White;
                switch (type) {
                    case OfficePresetShapeType.Rectangle:
                        shape = WordShape.AddVmlRectangle(this, width, height, fill);
                        break;
                    case OfficePresetShapeType.Ellipse:
                        shape = WordShape.AddVmlEllipse(this, width, height, fill);
                        break;
                    case OfficePresetShapeType.RoundRectangle:
                        shape = WordShape.AddVmlRoundedRectangle(this, width, height, fill, options.ArcSize ?? 0.25);
                        break;
                    case OfficePresetShapeType.Line:
                        return WordShape.AddVmlLine(this, OfficeLength.Zero, OfficeLength.Zero, width, height, options.StrokeColor, options.StrokeWidth);
                    default:
                        throw new NotSupportedException($"VML can draw only rectangles, rounded rectangles, ellipses and lines, not {type}. Use DrawingML.");
                }
                if (options.StrokeColor.HasValue || options.StrokeWidth.HasValue) {
                    shape.Stroked = true;
                    shape.StrokeColor = options.StrokeColor ?? OfficeColor.Black;
                    shape.StrokeWidth = options.StrokeWidth ?? OfficeLength.Points(1);
                }
                return shape;
            }

            OfficeLength? left = options?.Left ?? (options?.Top.HasValue == true ? OfficeLength.Zero : null);
            OfficeLength? top = options?.Top ?? (options?.Left.HasValue == true ? OfficeLength.Zero : null);
            shape = WordShape.AddDrawingShape(this, type, width, height, left, top);
            if (options?.FillColor is OfficeColor fillColor) shape.FillColor = fillColor;
            if (options?.StrokeColor is OfficeColor strokeColor) shape.StrokeColor = strokeColor;
            if (options?.StrokeWidth is OfficeLength strokeWidth) shape.StrokeWidth = strokeWidth;
            return shape;
        }

        /// <summary>Adds a VML polygon through the supplied points.</summary>
        /// <param name="points">VML point list, for example <c>"0,0 100,0 50,80"</c>, in points.</param>
        /// <param name="fillColor">Fill colour; white when omitted.</param>
        /// <param name="strokeColor">Outline colour; black when omitted.</param>
        public WordShape AddPolygon(string points, OfficeColor? fillColor = null, OfficeColor? strokeColor = null) =>
            WordShape.AddVmlPolygon(this, points, fillColor ?? OfficeColor.White, strokeColor ?? OfficeColor.Black);

        /// <summary>Adds a VML line and returns the created line.</summary>
        /// <param name="startX">Start X coordinate.</param>
        /// <param name="startY">Start Y coordinate.</param>
        /// <param name="endX">End X coordinate.</param>
        /// <param name="endY">End Y coordinate.</param>
        /// <param name="color">Stroke color; black when omitted.</param>
        /// <param name="strokeWidth">Stroke thickness; one point when omitted.</param>
        public WordLine AddLine(OfficeLength startX, OfficeLength startY, OfficeLength endX, OfficeLength endY,
            OfficeColor? color = null, OfficeLength? strokeWidth = null) {
            return new WordLine(this, startX, startY, endX, endY,
                WordRunColor.Resolve(color ?? OfficeColor.Black, _document).ToRgbHex(), strokeWidth ?? OfficeLength.Points(1));
        }
    }
}
