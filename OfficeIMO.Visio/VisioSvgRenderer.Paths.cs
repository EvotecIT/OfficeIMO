using System.Text;
using System.Xml;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;


namespace OfficeIMO.Visio {
    internal static partial class VisioSvgRenderer {
        private static string BuildPath(VisioPage page, VisioShape shape, IReadOnlyList<(double X, double Y)> localPoints, VisioRenderProjection projection, bool isClosed) {
            List<OfficePoint> points = new(localPoints.Count);
            VisioNativeShapeTransform transform = VisioNativeShapeTransform.Create(shape);
            for (int i = 0; i < localPoints.Count; i++) {
                OfficePoint point = transform.PagePoint(localPoints[i].X, localPoints[i].Y);
                (double x, double y) = ToSvg(page, point.X, point.Y, projection);
                points.Add(new OfficePoint(x, y));
            }

            return OfficeSvgFormatting.FormatMoveLinePathData(points, isClosed);
        }

        /// <summary>Writes a geometry path, using its exact line and cubic segments when it has them.</summary>
        private static string BuildPath(VisioPage page, VisioShape shape, VisioShapeGeometryPath path, VisioRenderProjection projection, bool isClosed) {
            if (path.Segments is not { Count: > 1 } segments) return BuildPath(page, shape, path.Points, projection, isClosed);
            VisioNativeShapeTransform transform = VisioNativeShapeTransform.Create(shape);
            OfficePoint Map((double X, double Y) local) {
                OfficePoint point = transform.PagePoint(local.X, local.Y);
                (double x, double y) = ToSvg(page, point.X, point.Y, projection);
                return new OfficePoint(x, y);
            }

            return FormatSegments(segments, Map, isClosed);
        }

        /// <summary>Formats line and cubic segments in the renderer's spaced path syntax (M x y L x y C x1 y1 x2 y2 x y).</summary>
        private static string FormatSegments(IReadOnlyList<VisioGeometrySegment> segments, Func<(double X, double Y), OfficePoint> map, bool isClosed) {
            var builder = new StringBuilder();
            void Append(OfficePoint point) => builder.Append(Format(point.X)).Append(' ').Append(Format(point.Y));
            builder.Append("M ");
            Append(map(segments[0].End));
            for (int i = 1; i < segments.Count; i++) {
                VisioGeometrySegment segment = segments[i];
                if (segment.IsCubic) {
                    builder.Append(" C ");
                    Append(map(segment.Control1));
                    builder.Append(' ');
                    Append(map(segment.Control2));
                    builder.Append(' ');
                } else {
                    builder.Append(" L ");
                }
                Append(map(segment.End));
            }
            if (isClosed) builder.Append(" Z");
            return builder.ToString();
        }

        private static (double X, double Y) GetPagePoint(VisioShape shape, double x, double y) {
            OfficePoint point = VisioNativeShapeTransform.Create(shape).PagePoint(x, y);
            return (point.X, point.Y);
        }

        private static (double Left, double Bottom, double Right, double Top) GetPageBounds(VisioShape shape) {
            (double x1, double y1) = GetPagePoint(shape, 0, 0);
            (double x2, double y2) = GetPagePoint(shape, shape.WidthInches, 0);
            (double x3, double y3) = GetPagePoint(shape, 0, shape.HeightInches);
            (double x4, double y4) = GetPagePoint(shape, shape.WidthInches, shape.HeightInches);
            double left = Math.Min(Math.Min(x1, x2), Math.Min(x3, x4));
            double right = Math.Max(Math.Max(x1, x2), Math.Max(x3, x4));
            double bottom = Math.Min(Math.Min(y1, y2), Math.Min(y3, y4));
            double top = Math.Max(Math.Max(y1, y2), Math.Max(y3, y4));
            return (left, bottom, right, top);
        }

        private static void ResolveFallbackEndpoint(
            double sourceLeft,
            double sourceBottom,
            double sourceRight,
            double sourceTop,
            double targetLeft,
            double targetBottom,
            double targetRight,
            double targetTop,
            out double x,
            out double y) {
            OfficeGeometry.ResolveRectangleBoundaryEndpoint(
                sourceLeft,
                sourceBottom,
                sourceRight,
                sourceTop,
                targetLeft,
                targetBottom,
                targetRight,
                targetTop,
                out x,
                out y);
        }

        private static double PointsToSvgPixels(double points, double scale) {
            return points * scale / 72D;
        }

        private static string BuildOpenPath(VisioPage page, IReadOnlyList<(double X, double Y)> points, VisioRenderProjection projection) {
            List<OfficePoint> svgPoints = new(points.Count);
            for (int i = 0; i < points.Count; i++) {
                (double x, double y) = ToSvg(page, points[i].X, points[i].Y, projection);
                svgPoints.Add(new OfficePoint(x, y));
            }

            return OfficeSvgFormatting.FormatMoveLinePathData(svgPoints);
        }

        /// <summary>Writes a native connector route with its exact arcs and Béziers; other routes are polylines.</summary>
        private static string BuildConnectorPath(VisioPage page, VisioConnector connector, IReadOnlyList<(double X, double Y)> points, VisioRenderProjection projection) {
            VisioConnectorNativeGeometry? native = connector.NativeGeometry;
            if (native == null || !native.TryGetRoute(connector, out VisioShape? shape, out VisioShapeGeometryPath? route) ||
                route!.Segments is not { Count: > 1 } segments) {
                return BuildOpenPath(page, points, projection);
            }

            OfficePoint Map((double X, double Y) local) {
                (double pageX, double pageY) = native.ToPage(shape!, local.X, local.Y);
                (double x, double y) = ToSvg(page, pageX, pageY, projection);
                return new OfficePoint(x, y);
            }

            return FormatSegments(segments, Map, route.IsClosed);
        }

        private static (double X, double Y) ToSvg(VisioPage page, double x, double y, VisioRenderProjection projection) =>
            projection.PagePoint(x, y);

        private static double Distance((double X, double Y) a, (double X, double Y) b) =>
            OfficeIMO.Drawing.OfficeGeometry.Distance(a, b);

        private static double RadiansToDegrees(double radians) => OfficeGeometry.RadiansToDegrees(radians);

        private static string Format(double value) => OfficeSvgFormatting.FormatNumber(value);
    }
}
