using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    internal static partial class VisioPngRenderer {
        /// <summary>Draws the shadow behind the shape or connector that casts it.</summary>
        private static void DrawShadow(RasterCanvas canvas, VisioShadowOutlines? outlines, Func<(double X, double Y), (double X, double Y)> map, (double X, double Y) pin) {
            if (outlines == null) return;
            double density = canvas.Projection.PhysicalDensity;
            Func<(double X, double Y), OfficePoint> place = outlines.Shadow.Place(point => {
                (double x, double y) = map(point);
                return new OfficePoint(x, y);
            }, new OfficePoint(pin.X, pin.Y), density);
            if (outlines.Blur(place, canvas.Projection) is { } blurred) {
                canvas.DrawBlurred(blurred);
                return;
            }
            (double X, double Y) Place((double X, double Y) point) {
                OfficePoint placed = place(point);
                return (placed.X, placed.Y);
            }
            Color color = outlines.Shadow.Color;
            if (outlines.Filled.Count > 0)
                canvas.FillPolygonsEvenOdd(outlines.Filled.Select(path => path.Flatten(canvas.Projection.GeometryDensity).Select(Place).ToList()).ToList(), color);
            double weight = Math.Max(outlines.Weight * density, 1D);
            double[]? dashes = VisioLineRendering.GetDashes(outlines.LinePattern, weight, roundCaps: true);
            foreach (VisioShapeGeometryPath path in outlines.Stroked)
                StrokeRenderedPreservedPath(canvas, new RenderedPreservedPath(path, path.Flatten(canvas.Projection.GeometryDensity).Select(Place).ToList()), color, weight, dashes);
            foreach (VisioArrowOutline arrow in outlines.Arrows) DrawArrow(canvas, arrow, color, Place);
        }
    }
}
