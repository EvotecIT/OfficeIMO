using System.Globalization;
using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    internal static partial class VisioPngRenderer {

        private sealed class RasterCanvas {
            private readonly OfficeRasterRenderTarget _target;
            private readonly OfficeRasterCanvas _canvas;

            internal RasterCanvas(
                int width,
                int height,
                int supersampling,
                Color? background,
                OfficeFontFaceCollection? fonts,
                IOfficeTextShapingProvider? textShapingProvider,
                string? textShapingLanguage,
                ICollection<OfficeDiagnostic>? diagnosticSink,
                string? diagnosticSource,
                System.Threading.CancellationToken cancellationToken) {
                Supersampling = supersampling;
                _target = new OfficeRasterRenderTarget(width, height, supersampling, background);
                _canvas = new OfficeRasterCanvas(
                    _target,
                    (OfficeTrueTypeFont?)null,
                    fonts,
                    textShapingProvider,
                    textShapingLanguage,
                    diagnosticSink,
                    diagnosticSource,
                    cancellationToken);
            }

            internal VisioRenderProjection Projection { get; set; }

            internal int Supersampling { get; }

            internal OfficeTrueTypeFont? OutlineFont => _canvas.OutlineFont;

            internal OfficeFontFaceCollection? Fonts => _canvas.Fonts;

            internal IOfficeTextShapingProvider? TextShapingProvider => _canvas.TextShapingProvider;

            internal string? TextShapingLanguage => _canvas.TextShapingLanguage;

            internal System.Threading.CancellationToken CancellationToken => _canvas.CancellationToken;

            internal void FillPolygon(IReadOnlyList<(double X, double Y)> points, Color color) {
                _canvas.FillPolygon(points, color);
            }

            internal void FillPolygonsEvenOdd(IReadOnlyList<List<(double X, double Y)>> contours, Color color) {
                _canvas.FillPolygonsEvenOdd(contours, color);
            }

            internal void FillPolygonsEvenOdd(IReadOnlyList<List<(double X, double Y)>> contours, Func<double, double, Color> paint) =>
                _canvas.FillContourPaint(contours.Select(contour => (IReadOnlyList<OfficePoint>)contour.Select(point => new OfficePoint(point.X, point.Y)).ToList()).ToList(), OfficeFillRule.EvenOdd, paint);

            internal void StrokePolygon(IReadOnlyList<(double X, double Y)> points, Color color, double width, double[]? dashes) {
                if (dashes == null || points.Count == 0) _canvas.DrawStyledPolygon(points, color, width);
                else _canvas.DrawPatternedPolyline(points.Concat(new[] { points[0] }).ToList(), color, width, dashes);
            }

            internal void StrokePolyline(IReadOnlyList<(double X, double Y)> points, Color color, double width, double[]? dashes) {
                _canvas.DrawPatternedPolyline(points, color, width, dashes);
            }

            internal void DrawEllipse(double cx, double cy, double rx, double ry, Color fill, Color stroke, double width, double[]? dashes = null, double rotationRadians = 0D, double rotationCenterX = 0D, double rotationCenterY = 0D) {
                double degrees = RadiansToCanvasDegrees(rotationRadians);
                _canvas.DrawStyledEllipse(cx, cy, rx, ry, fill, dashes == null ? stroke : Color.Transparent, width, OfficeStrokeDashStyle.Solid, degrees, rotationCenterX, rotationCenterY);
                if (dashes != null) _canvas.DrawPatternedEllipse(cx, cy, rx, ry, stroke, width, dashes, degrees, rotationCenterX, rotationCenterY);
            }

            internal void DrawArc(double cx, double cy, double rx, double ry, double startDegrees, double endDegrees, Color color, double width, double rotationRadians = 0D, double rotationCenterX = 0D, double rotationCenterY = 0D) {
                _canvas.DrawArc(cx, cy, rx, ry, startDegrees, endDegrees, color, width, RadiansToCanvasDegrees(rotationRadians), rotationCenterX, rotationCenterY);
            }

            internal void DrawImage(OfficeRasterImage image, double x, double y, double width, double height) =>
                DrawImage(image, x, y, width, height, 0D, x + (width / 2D), y + (height / 2D));

            internal void DrawImage(OfficeRasterImage image, double x, double y, double width, double height, double rotationRadians, double rotationCenterX, double rotationCenterY) {
                _canvas.DrawImage(image, x, y, width, height, RadiansToCanvasDegrees(rotationRadians), rotationCenterX, rotationCenterY);
            }

            internal void DrawImage(OfficeRasterImage image, OfficeImageProjection projection) {
                _canvas.DrawImage(image, projection);
            }

            internal void DrawBlurred(OfficeBlurredShapeEffect effect) {
                double density = effect.ChoosePixelsPerUnit(1D, OfficeBlurredShapeEffect.MaxRasterPixels);
                OfficeTransform transform = effect.CreateImageTransform(density, 0D, 0D);
                if (!_canvas.IntersectsVisibleSurface(transform, Math.Ceiling(effect.LocalWidth * density), Math.Ceiling(effect.LocalHeight * density))) return;
                _canvas.DrawAffineImage(effect.Render(density, CancellationToken), transform, effect.Opacity, interpolate: true);
            }

            internal double MeasureText(
                string? text,
                double height,
                string? fontFamily,
                OfficeFontStyle style) =>
                _canvas.MeasureText(text, height, fontFamily, style);

            internal void DrawTextLine(string text, double anchorX, double top, double height, Color color, bool bold, bool italic, OfficeAlignment alignment, double rotationRadians, double rotationCenterX, double rotationCenterY) {
                _canvas.DrawTextLine(text, anchorX, top, height, color, bold, italic, alignment, RadiansToCanvasDegrees(rotationRadians), rotationCenterX, rotationCenterY);
            }

            internal void DrawTextBox(
                OfficeTextBlockRenderPlan plan,
                Color color,
                bool bold,
                bool italic,
                bool underline,
                string? fontFamily,
                double rotationRadians,
                double rotationCenterX,
                double rotationCenterY,
                Color? backgroundColor,
                double backgroundPaddingX,
                double backgroundPaddingY,
                OfficeTextDecorationStyle underlineStyle = OfficeTextDecorationStyle.None,
                OfficeTextDecorationStyle strikethroughStyle = OfficeTextDecorationStyle.None,
                OfficeTextBaseline baseline = OfficeTextBaseline.Normal) {
                OfficeTextBlockRenderer.DrawRasterTextBox(
                    _canvas,
                    plan,
                    color,
                    bold,
                    italic,
                    underline,
                    rotationDegrees: RadiansToCanvasDegrees(rotationRadians),
                    rotationCenterX: rotationCenterX,
                    rotationCenterY: rotationCenterY,
                    backgroundColor: backgroundColor,
                    backgroundPaddingX: backgroundPaddingX,
                    backgroundPaddingY: backgroundPaddingY,
                    centerLineInLineHeight: false,
                    underlineOffsetFactor: 0.92D,
                    strikethrough: strikethroughStyle != OfficeTextDecorationStyle.None,
                    fontFamily: fontFamily,
                    underlineStyle: underlineStyle,
                    strikethroughStyle: strikethroughStyle,
                    baseline: baseline);
            }

            internal byte[] Resolve() {
                return _target.ResolveRgba();
            }

            internal void DrawRichText(OfficeRichTextBlockLayout layout, double left, double top, double width, double height,
                OfficeAlignment alignment, OfficeTextVerticalAlignment verticalAlignment,
                double rotationRadians, double rotationCenterX, double rotationCenterY) =>
                OfficeTextBlockRenderer.DrawRasterRichTextBlock(_canvas, layout, left, top, width, height,
                    alignment, verticalAlignment, RadiansToCanvasDegrees(rotationRadians), rotationCenterX, rotationCenterY,
                    centerLineInLineHeight: false);

            internal void DrawRichTextBackground(OfficeTextBlockBackgroundBounds bounds, Color color,
                double rotationRadians, double rotationCenterX, double rotationCenterY) {
                if (Math.Abs(rotationRadians) <= 0.000001D)
                    _canvas.FillRectangle(bounds.Left, bounds.Top, bounds.Width, bounds.Height, color);
                else _canvas.FillPolygon(bounds.GetRotatedCorners(RadiansToCanvasDegrees(rotationRadians), rotationCenterX, rotationCenterY), color);
            }

            internal void FillRectangle(double x, double y, double width, double height, Color color) {
                _canvas.FillRectangle(x, y, width, height, color);
            }

            // Callers already converted native upward-Y angles to clockwise raster radians.
            private static double RadiansToCanvasDegrees(double radians) => OfficeGeometry.RadiansToDegrees(radians);

        }
    }
}
