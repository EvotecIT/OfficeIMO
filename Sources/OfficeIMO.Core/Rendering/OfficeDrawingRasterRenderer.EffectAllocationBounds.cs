namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingRasterRenderer {
    // Only trim trailing transparent storage on the existing source texel grid.
    // Drawing dimensions/elements, layer placement, opacity and the public scene stay unchanged.
    private static bool TryResolveFilledPrimitiveEffectPixelBounds(
        OfficeRasterCanvas canvas, OfficeDrawingEffectGroup effect, EffectTextLayerPlan layer,
        OfficeTransform pixelTransform, double fullWidth, double fullHeight,
        CancellationToken cancellationToken, out int widthPixels, out int heightPixels) {
        widthPixels = 0; heightPixels = 0;
        if (layer.Drawing.PostCompositionColorTransform != null || effect.BlendMode != OfficeBlendMode.Normal || effect.SoftMask != null ||
            effect.UnfilteredGeometryBounds.HasValue || effect.IsSvgMarkerPaint || effect.HasCompleteLocalPaintBounds ||
            layer.Left != 0D || layer.ParagraphInk.Count != 0 || layer.Drawing.Elements.Count == 0 ||
            canvas.CoordinateScaleX != 1D || canvas.CoordinateScaleY != 1D ||
            layer.ScaleX != layer.ScaleY || !IsFiniteEffectAllocation(layer.ScaleX) || layer.ScaleX <= 0D ||
            pixelTransform.M11 != 1D || pixelTransform.M12 != 0D || pixelTransform.M21 != 0D || pixelTransform.M22 != 1D ||
            !IsExactEffectPixelTranslation(pixelTransform.OffsetX) || !IsExactEffectPixelTranslation(pixelTransform.OffsetY) ||
            !IsFiniteEffectAllocation(fullWidth) || !IsFiniteEffectAllocation(fullHeight)) return false;
        int maximumDimension = OfficeRasterImageEncoder.GetMaximumDimension(OfficeImageExportFormat.Png);
        // Preserve the original encoder-dimension rejection, rather than making an oversized
        // authored surface admissible merely because its paint happens to be small.
        if (fullWidth > maximumDimension || fullHeight > maximumDimension) return false;

        double scale = layer.ScaleX;
        double right = 0D, bottom = 0D;
        var inspection = new SamplingInspectionContext(cancellationToken);
        foreach (OfficeDrawingElement element in layer.Drawing.Elements) {
            if (!inspection.TryConsume() || element is not OfficeDrawingShape positioned) return false;
            OfficeShape shape = positioned.Shape;
            if (shape.Kind != OfficeShapeKind.Rectangle && shape.Kind != OfficeShapeKind.RoundedRectangle && shape.Kind != OfficeShapeKind.Ellipse)
                return false;
            if (shape.Shadow != null || shape.Glow != null || shape.ClipPath != null || HasNonIdentityTransform(shape.Transform) ||
                shape.StrokeWidth != 0D || !IsFiniteEffectOpacity(shape.FillOpacity) || !IsFiniteEffectOpacity(shape.StrokeOpacity) ||
                (!shape.FillColor.HasValue && shape.FillGradient == null && shape.FillRadialGradient == null) ||
                !IsFiniteEffectAllocation(shape.Width) || !IsFiniteEffectAllocation(shape.Height) || shape.Width <= 0D || shape.Height <= 0D ||
                !IsFiniteEffectAllocation(positioned.X) || !IsFiniteEffectAllocation(positioned.Y) ||
                (shape.Kind == OfficeShapeKind.RoundedRectangle && (!IsFiniteEffectAllocation(shape.CornerRadius) || shape.CornerRadius < 0D)))
                return false;

            // Match RenderShapeGeometry's physical arithmetic and exact contour factories.
            // Using (X + Width) * scale instead could cross a pixel ceiling by an ulp.
            double x = positioned.X * scale, y = positioned.Y * scale;
            double width = shape.Width * scale, height = shape.Height * scale;
            IReadOnlyList<OfficePoint> contour = shape.Kind == OfficeShapeKind.Rectangle
                ? CreateRectangleContour(x, y, width, height)
                : OffsetPoints(shape.Kind == OfficeShapeKind.Ellipse
                    ? CreateEllipseContour(width, height, 1D)
                    : CreateRoundedRectangleContour(width, height, shape.CornerRadius * scale, 1D), x, y, 1D);
            foreach (OfficePoint point in contour) {
                if (!inspection.TryConsume() || !IsFiniteEffectAllocation(point.X) || !IsFiniteEffectAllocation(point.Y)) return false;
                right = Math.Max(right, point.X);
                bottom = Math.Max(bottom, point.Y);
            }
            // The union cannot shrink after it already requires the full surface.
            if (right >= fullWidth && bottom >= fullHeight) return false;
        }

        // FillContourPaint writes through ceil(max)-1 and clips negative paint at zero.
        // Keep that original leading boundary; do not translate or add a guessed halo.
        widthPixels = (int)Math.Min(fullWidth, Math.Ceiling(right));
        heightPixels = (int)Math.Min(fullHeight, Math.Ceiling(bottom));
        if (widthPixels <= 0 || heightPixels <= 0 || (widthPixels == fullWidth && heightPixels == fullHeight)) return false;
        return true;
    }

    /// <summary>
    /// Limits the layer of a blended group that holds only shapes to the area of those shapes. A page can blend
    /// hundreds of small shapes one by one, and a page-sized surface for each of them is mostly transparent.
    /// </summary>
    private static bool TryBoundBlendedShapeLayer(OfficeDrawingEffectGroup effect, OfficeRasterCanvas canvas,
        ref EffectTextLayerPlan layer, ref OfficeTransform pixelTransform, double fullWidth, double fullHeight,
        CancellationToken cancellationToken, out int width, out int height) {
        width = 0; height = 0;
        OfficeDrawing drawing = layer.Drawing;
        if (effect.BlendMode == OfficeBlendMode.Normal || effect.SoftMask != null || drawing.PostCompositionColorTransform != null ||
            effect.InnerDrawing.KnocksOutEarlierElements || effect.InnerDrawing.CompositesOverBackdrop ||
            effect.UnfilteredGeometryBounds.HasValue || effect.IsSvgMarkerPaint || effect.HasCompleteLocalPaintBounds ||
            layer.Left != 0D || layer.ParagraphInk.Count != 0 || drawing.Elements.Count == 0 ||
            !(fullWidth > 0D) || !(fullHeight > 0D) || fullWidth > int.MaxValue || fullHeight > int.MaxValue) return false;
        if (layer.Interpolate) {
            var step = OfficeRasterCanvas.AffineImageSamplingStep((int)fullWidth, (int)fullHeight,
                pixelTransform.Then(OfficeTransform.Scale(canvas.CoordinateScaleX, canvas.CoordinateScaleY)));
            if (step.X != 1D || step.Y != 1D) return false;
        }
        double left = fullWidth, top = fullHeight, right = 0D, bottom = 0D;
        var inspection = new SamplingInspectionContext(cancellationToken);
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (!inspection.TryConsume() || element is not OfficeDrawingShape { Shape: { } shape } positioned ||
                shape.Shadow != null || shape.Glow != null || HasNonIdentityTransform(shape.Transform) ||
                shape.StrokeStartMarker != null || shape.StrokeEndMarker != null || !StaysInsideItsCanvas(shape)) return false;
            // Miter joins reach furthest beyond the outline.
            double padding = shape.StrokeWidth * Math.Max(1D, shape.StrokeMiterLimit);
            double x1 = (positioned.X - padding) * layer.ScaleX, y1 = (positioned.Y - padding) * layer.ScaleY;
            double x2 = (positioned.X + shape.Width + padding) * layer.ScaleX, y2 = (positioned.Y + shape.Height + padding) * layer.ScaleY;
            if (!IsFiniteEffectAllocation(x1) || !IsFiniteEffectAllocation(y1) || !IsFiniteEffectAllocation(x2) || !IsFiniteEffectAllocation(y2)) return false;
            left = Math.Min(left, x1); top = Math.Min(top, y1);
            right = Math.Max(right, x2); bottom = Math.Max(bottom, y2);
        }
        // Two more pixels hold the antialiased edge and the neighbours that sampling reads.
        left = Math.Max(0D, Math.Floor(left) - 2D);
        top = Math.Max(0D, Math.Floor(top) - 2D);
        right = Math.Min(fullWidth, Math.Ceiling(right) + 2D);
        bottom = Math.Min(fullHeight, Math.Ceiling(bottom) + 2D);
        if (right <= left || bottom <= top || (right - left) * (bottom - top) > fullWidth * fullHeight / 2D) return false;
        width = (int)(right - left); height = (int)(bottom - top);
        CropLayer(ref layer, ref pixelTransform, left, top, width, height);
        return true;
    }

    // A path may declare a canvas smaller than its commands.
    private static bool StaysInsideItsCanvas(OfficeShape shape) {
        const double Tolerance = 0.001D;
        bool Inside(OfficePoint point) => point.X >= -Tolerance && point.Y >= -Tolerance &&
            point.X <= shape.Width + Tolerance && point.Y <= shape.Height + Tolerance;
        foreach (OfficePathCommand command in shape.PathCommands) {
            if (command.Kind == OfficePathCommandKind.Close) continue;
            if (!Inside(command.Point) || command.Kind is OfficePathCommandKind.QuadraticBezierTo or OfficePathCommandKind.CubicBezierTo && !Inside(command.ControlPoint1) ||
                command.Kind == OfficePathCommandKind.CubicBezierTo && !Inside(command.ControlPoint2)) return false;
        }
        return true;
    }

    private static bool IsFiniteEffectAllocation(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static bool IsFiniteEffectOpacity(double? value) => !value.HasValue || IsFiniteEffectAllocation(value.Value);

    private static bool IsExactEffectPixelTranslation(double value) =>
        IsFiniteEffectAllocation(value) && Math.Abs(value) <= int.MaxValue && value == Math.Truncate(value);
}
