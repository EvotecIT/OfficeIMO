using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Paints the block's existing detached scene through the same scale group without cloning it into a temporary drawing.</summary>
        private void DrawScaledCanvasDrawing(OfficeDrawing drawing, double scaleX, double scaleY,
            double originX, double originTopY) {
            if (_drawingSourceStructure == null && WritesOpaqueGroupsInline &&
                TryDrawScaledPlainShapes(drawing, scaleX, scaleY, originX, originTopY)) return;
            DrawScaledDrawingGroup(drawing, scaleX, scaleY, originX, originTopY);
        }

        // The captures live here so a table's backgrounds and borders allocate no closure.
        private void DrawScaledDrawingGroup(OfficeDrawing drawing, double scaleX, double scaleY,
            double originX, double originTopY) {
            var metrics = new DrawingTextMetricsState(currentOpts, cancellationToken, drawingTextCanvases);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeTransform transform = ToTopLeftPageTransform(OfficeTransform.Scale(scaleX, scaleY), originX, originTopY);
            RenderEffectGroup(transform, 1D,
                () => DrawDrawingElements(drawing, originX, originTopY, metrics));
        }

        // One builder writes every plain shape of the document; it holds no state between shapes.
        private ContentStreamBuilder? _plainShapeContent;

        /// <summary>
        /// Draws a scaled drawing that holds only filled rectangles and solid horizontal or vertical lines, such as
        /// the backgrounds and borders of an HTML table, directly in page coordinates. Scaling moves their edges and
        /// nothing else, so the page needs no matrix for each of them. Returns false for any other drawing.
        /// </summary>
        private bool TryDrawScaledPlainShapes(OfficeDrawing drawing, double scaleX, double scaleY, double originX, double originTopY) {
            for (int index = 0; index < drawing.Elements.Count; index++) {
                if (drawing.Elements[index] is not OfficeDrawingShape element || !ScalesAsPlainGeometry(element.Shape)) return false;
            }

            pageDirty |= drawing.Elements.Count > 0;
            ContentStreamBuilder content = _plainShapeContent ??= new ContentStreamBuilder(sb);
            // The numbers are the ones a reader gets from the scale matrix and the coordinates written inside it,
            // so edges land on the same device pixels as they do in a drawing that keeps its matrix.
            double offsetX = originX * (1D - scaleX), offsetY = originTopY * (1D - scaleY);
            double PageX(double x) => ScaledCoordinate(x, scaleX, offsetX);
            double PageY(double y) => ScaledCoordinate(y, scaleY, offsetY);
            for (int index = 0; index < drawing.Elements.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                var element = (OfficeDrawingShape)drawing.Elements[index];
                OfficeShape shape = element.Shape;
                double x = originX + element.X;
                double top = originTopY - element.Y;
                if (shape.Kind == OfficeShapeKind.Rectangle) {
                    if (ToPdfColor(shape.FillColor) is not { } fill) continue;
                    content.Reset(sb).SaveState().FillColor(fill)
                        .Rectangle(PageX(x), PageY(top - shape.Height), ScaledCoordinate(shape.Width, scaleX, 0D),
                            ScaledCoordinate(shape.Height, scaleY, 0D), preciseCoordinates: true)
                        .FillPath().RestoreState();
                    continue;
                }

                OfficePoint start = shape.Points[0], end = shape.Points[1];
                double thickness = ScaledCoordinate(shape.StrokeWidth, start.Y == end.Y ? scaleY : scaleX, 0D);
                ContentStreamBuilder.AppendGraphicsSave(sb);
                content.Reset(sb)
                    .StrokeColor(ToPdfColor(shape.StrokeColor)!.Value)
                    .LineWidth(thickness, preciseCoordinates: true);
                ApplyStrokeStyle(content, OfficeStrokeDashStyle.Solid, thickness, shape.StrokeLineCap, shape.StrokeLineJoin);
                content.MoveTo(PageX(x + start.X), PageY(top - start.Y), preciseCoordinates: true)
                    .LineTo(PageX(x + end.X), PageY(top - end.Y), preciseCoordinates: true)
                    .StrokePath();
                ContentStreamBuilder.AppendGraphicsRestore(sb);
            }
            return true;
        }

        private static double ScaledCoordinate(double value, double scale, double offset) =>
            Math.Round(Math.Round(value, 3, MidpointRounding.AwayFromZero) * scale + Math.Round(offset, 6), 6);

        private static bool ScalesAsPlainGeometry(OfficeShape shape) {
            if (shape.Transform.HasValue || shape.ClipPath != null || shape.Shadow != null || shape.Glow != null ||
                shape.StrokeStartMarker != null || shape.StrokeEndMarker != null ||
                shape.FillGradient != null || shape.FillRadialGradient != null ||
                shape.StrokeGradient != null || shape.StrokeRadialGradient != null) return false;
            var opacity = ResolveShapePaintOpacity(shape);
            if (opacity.Fill < 1D || opacity.Stroke < 1D) return false;
            bool stroked = shape.StrokeWidth > 0D && ToPdfColor(shape.StrokeColor) != null;
            if (shape.Kind == OfficeShapeKind.Rectangle) return !stroked;
            return shape.Kind == OfficeShapeKind.Line && stroked && shape.Points.Count == 2 &&
                (shape.Points[0].X == shape.Points[1].X) != (shape.Points[0].Y == shape.Points[1].Y) &&
                shape.StrokeDashStyle == OfficeStrokeDashStyle.Solid && !RequiresExactStrokeWriter(shape) &&
                (shape.StrokeLineCap ?? OfficeStrokeLineCap.Butt) == OfficeStrokeLineCap.Butt;
        }
    }
}
