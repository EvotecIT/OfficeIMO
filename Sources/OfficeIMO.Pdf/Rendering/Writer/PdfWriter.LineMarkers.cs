using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Projects decorations once for body and running header/footer drawing paths.</summary>
    private static IReadOnlyList<OfficeShape> CreateLineMarkerShapes(OfficeShape source) {
        if (source.StrokeWidth <= 0D || (source.StrokeColor == null && source.StrokeGradient == null && source.StrokeRadialGradient == null)
            || (source.StrokeStartMarker == null && source.StrokeEndMarker == null)) return Array.Empty<OfficeShape>();
        var markers = new List<OfficeShape>(2);
        if (OfficeLineMarkerGeometry.TryEndpoints(source, out var start, out var startDirection, out var end, out var endDirection)) {
            AddMarker(source.StrokeStartMarker, start, startDirection);
            AddMarker(source.StrokeEndMarker, end, endDirection);
        }
        return markers;

        void AddMarker(OfficeLineMarker? marker, OfficePoint tip, OfficePoint direction) {
            IReadOnlyList<OfficePathCommand> commands = OfficeLineMarkerGeometry.CreateContourCommands(marker, tip, direction);
            if (commands.Count == 0) return;
            bool open = marker!.Kind == OfficeLineMarkerKind.Arrow;
            var paint = OfficeShape.Path(Math.Max(.0001D, source.Width), Math.Max(.0001D, source.Height), commands);
            paint.Transform = source.Transform;
            paint.ClipPath = source.ClipPath?.Clone();
            if (open) {
                paint.StrokeColor = source.StrokeColor;
                paint.StrokeGradient = source.StrokeGradient?.Clone();
                paint.StrokeRadialGradient = source.StrokeRadialGradient?.Clone();
                paint.StrokeWidth = source.StrokeWidth;
                paint.StrokeOpacity = source.StrokeOpacity;
                paint.StrokeLineCap = marker.RoundCaps ? OfficeStrokeLineCap.Round : source.StrokeLineCap; paint.StrokeLineJoin = source.StrokeLineJoin;
                paint.StrokeMiterLimit = source.StrokeMiterLimit;
            } else {
                paint.FillColor = source.StrokeColor;
                paint.FillGradient = source.StrokeGradient?.Clone();
                paint.FillRadialGradient = source.StrokeRadialGradient?.Clone();
                paint.FillOpacity = source.StrokeOpacity;
            }
            markers.Add(paint);
        }
    }

    private sealed partial class LayoutContext {
        private void DrawShapeMarkersAt(OfficeShape source, double x, double bottomY) {
            foreach (OfficeShape marker in CreateLineMarkerShapes(source))
                DrawShapeGeometryAt(marker, x, bottomY + source.Height - marker.Height);
        }
    }

    private static void DrawHeaderFooterShapeMarkersAt(System.Text.StringBuilder sb, LayoutResult.Page page, OfficeShape source, double x, double bottomY) {
        foreach (OfficeShape marker in CreateLineMarkerShapes(source))
            DrawHeaderFooterShapeGeometryAt(sb, page, marker, x, bottomY + source.Height - marker.Height);
    }
}
