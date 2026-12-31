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
    /// Limits the layer of a group to the area its content can paint on the visible surface. A page can hold hundreds
    /// of small transparent objects, and a page-sized surface for each of them is mostly empty.
    /// </summary>
    /// <returns><see langword="false"/> when the group paints nothing that shows.</returns>
    private static bool BoundLayerToPaint(OfficeDrawingEffectGroup effect, OfficeRasterCanvas canvas,
        ref EffectTextLayerPlan layer, ref OfficeTransform pixelTransform, double fullWidth, double fullHeight,
        CancellationToken cancellationToken, ref (double X, double Y) maskOffset, ref int width, ref int height) {
        OfficeDrawing drawing = layer.Drawing;
        if (drawing.PostCompositionColorTransform != null || effect.UnfilteredGeometryBounds.HasValue ||
            effect.IsSvgMarkerPaint || effect.HasCompleteLocalPaintBounds) return true;
        if (drawing.Elements.Count == 0) return false;
        if (effect.InnerDrawing.KnocksOutEarlierElements || layer.Left != 0D || layer.ParagraphInk.Count != 0 ||
            !(fullWidth > 0D) || !(fullHeight > 0D) || fullWidth > int.MaxValue || fullHeight > int.MaxValue) return true;
        OfficeTransform physical = pixelTransform.Then(OfficeTransform.Scale(canvas.CoordinateScaleX, canvas.CoordinateScaleY));
        if (layer.Interpolate) {
            var step = OfficeRasterCanvas.AffineImageSamplingStep((int)fullWidth, (int)fullHeight, physical);
            if (step.X != 1D || step.Y != 1D) return true;
        } else if (pixelTransform.M11 != 1D || pixelTransform.M12 != 0D || pixelTransform.M21 != 0D || pixelTransform.M22 != 1D ||
            !IsExactEffectPixelTranslation(pixelTransform.OffsetX) || !IsExactEffectPixelTranslation(pixelTransform.OffsetY) ||
            ContainsTilingPattern(drawing, 0, new SamplingInspectionContext(cancellationToken))) {
            // Nearest sampling decides between two texels by a rounding error at the edge of a tile or of a pixel that lies
            // between two others, and moving the content could decide the other way.
            return true;
        }
        if (!physical.TryInvert(out OfficeTransform inverse)) return true;
        var visible = inverse.TransformRectangleBounds(0D, 0D, canvas.Width, canvas.Height);
        var paint = GetPaintBounds(drawing, 2D / Math.Min(layer.ScaleX, layer.ScaleY), 0, new SamplingInspectionContext(cancellationToken)) ??
            (Left: 0D, Top: 0D, Right: drawing.Width, Bottom: drawing.Height);
        if (!IsFiniteEffectAllocation(visible.Left) || !IsFiniteEffectAllocation(visible.Top) ||
            !IsFiniteEffectAllocation(visible.Right) || !IsFiniteEffectAllocation(visible.Bottom)) return true;
        // Two more pixels hold the antialiased edge and the neighbours that sampling reads.
        double left = Math.Max(0D, Math.Floor(Math.Max(visible.Left, paint.Left * layer.ScaleX)) - 2D);
        double top = Math.Max(0D, Math.Floor(Math.Max(visible.Top, paint.Top * layer.ScaleY)) - 2D);
        double right = Math.Min(fullWidth, Math.Ceiling(Math.Min(visible.Right, paint.Right * layer.ScaleX)) + 2D);
        double bottom = Math.Min(fullHeight, Math.Ceiling(Math.Min(visible.Bottom, paint.Bottom * layer.ScaleY)) + 2D);
        if (right <= left || bottom <= top) return false;
        if ((right - left) * (bottom - top) > fullWidth * fullHeight / 2D) return true;
        width = (int)(right - left); height = (int)(bottom - top);
        maskOffset = (left / layer.ScaleX, top / layer.ScaleY);
        CropLayer(ref layer, ref pixelTransform, left, top, width, height);
        return true;
    }

    private static bool ContainsTilingPattern(OfficeDrawing drawing, int depth, SamplingInspectionContext inspection) {
        const int MaximumDepth = 32;
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (depth > MaximumDepth || !inspection.TryConsume() || element is OfficeDrawingTilingPattern ||
                element is OfficeDrawingGroup group && ContainsTilingPattern(group.InnerDrawing, depth + 1, inspection) ||
                element is OfficeDrawingEffectGroup effect && ContainsTilingPattern(effect.InnerDrawing, depth + 1, inspection)) return true;
        }
        return false;
    }

    /// <summary>Finds a rectangle that holds everything an element paints, or null when its content does not tell.</summary>
    internal static (double Left, double Top, double Right, double Bottom)? MeasurePaint(OfficeDrawingElement element, System.Threading.CancellationToken cancellationToken) =>
        GetPaintBounds(element, 0D, 0, new SamplingInspectionContext(cancellationToken));

    /// <summary>Finds a rectangle that holds everything a drawing paints, or null when its content does not tell.</summary>
    /// <param name="drawing">Measured drawing.</param>
    /// <param name="samplingMargin">How far resampling can spread a nested layer beyond its content.</param>
    /// <param name="depth">Number of enclosing drawings already measured.</param>
    /// <param name="inspection">Work limit shared by the whole measurement.</param>
    private static (double Left, double Top, double Right, double Bottom)? GetPaintBounds(
        OfficeDrawing drawing, double samplingMargin, int depth, SamplingInspectionContext inspection) {
        const int MaximumDepth = 32;
        if (depth > MaximumDepth || drawing.PostCompositionColorTransform != null) return null;
        (double Left, double Top, double Right, double Bottom) all =
            (double.PositiveInfinity, double.PositiveInfinity, double.NegativeInfinity, double.NegativeInfinity);
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (!inspection.TryConsume() || GetPaintBounds(element, samplingMargin, depth, inspection) is not { } bounds ||
                double.IsNaN(bounds.Left) || double.IsNaN(bounds.Top) || double.IsNaN(bounds.Right) || double.IsNaN(bounds.Bottom)) return null;
            if (bounds.Right < bounds.Left || bounds.Bottom < bounds.Top) continue;
            all = (Math.Min(all.Left, bounds.Left), Math.Min(all.Top, bounds.Top), Math.Max(all.Right, bounds.Right), Math.Max(all.Bottom, bounds.Bottom));
        }
        return all;
    }

    private static (double Left, double Top, double Right, double Bottom)? GetPaintBounds(
        OfficeDrawingElement element, double samplingMargin, int depth, SamplingInspectionContext inspection) {
        switch (element) {
            case OfficeDrawingShape { Shape: { } shape } positioned:
                if (shape.Shadow != null || shape.Glow != null || HasNonIdentityTransform(shape.Transform) ||
                    shape.StrokeStartMarker != null || shape.StrokeEndMarker != null ||
                    !StaysInsideItsCanvas(shape.PathCommands, shape.Width, shape.Height, shape.Points)) return null;
                // Miter joins reach furthest beyond the outline.
                double padding = shape.StrokeWidth * Math.Max(1D, shape.StrokeMiterLimit);
                return (positioned.X - padding, positioned.Y - padding,
                    positioned.X + shape.Width + padding, positioned.Y + shape.Height + padding);
            case OfficeDrawingImage image:
                return image.Projection.GetDestinationBounds();
            case OfficeDrawingTilingPattern { Area: var area }:
                return (area.X, area.Y, area.X + area.Width, area.Y + area.Height);
            case OfficeDrawingGroup group:
                OfficeClipPath clip = group.ClipPath;
                (double Left, double Top, double Right, double Bottom)? clipped =
                    clip.Kind != OfficeClipPathKind.Path || StaysInsideItsCanvas(clip.Commands, clip.Width, clip.Height)
                        ? (group.X, group.Y, group.X + clip.Width, group.Y + clip.Height) : null;
                if (GetPaintBounds(group.InnerDrawing, samplingMargin, depth + 1, inspection) is { } content) {
                    double x = group.X + group.ContentOffsetX, y = group.Y + group.ContentOffsetY;
                    content = (content.Left + x, content.Top + y, content.Right + x, content.Bottom + y);
                    clipped = clipped is { } limit
                        ? (Math.Max(limit.Left, content.Left), Math.Max(limit.Top, content.Top),
                            Math.Min(limit.Right, content.Right), Math.Min(limit.Bottom, content.Bottom))
                        : content;
                }
                return clipped is { } placed && group.FrameTransform is { HasTransform: true } frame && placed.Right >= placed.Left && placed.Bottom >= placed.Top
                    ? TransformEffectInk(placed, frame.CreateDestinationTransform()) : clipped;
            case OfficeDrawingEffectGroup effect:
                // Unwrapped text may reach beyond the canvas of a nested layer, and only a complete measurement excludes that.
                if (effect.UnfilteredGeometryBounds.HasValue || effect.IsSvgMarkerPaint || effect.HasCompleteLocalPaintBounds ||
                    GetPaintBounds(effect.InnerDrawing, samplingMargin, depth + 1, inspection) is not { } inner) return null;
                inner = (Math.Max(0D, inner.Left) - samplingMargin, Math.Max(0D, inner.Top) - samplingMargin,
                    Math.Min(effect.InnerDrawing.Width, inner.Right) + samplingMargin, Math.Min(effect.InnerDrawing.Height, inner.Bottom) + samplingMargin);
                return inner.Right < inner.Left || inner.Bottom < inner.Top ? inner : TransformEffectInk(inner, effect.Transform);
            default:
                return null;
        }
    }

    // A path, line or polygon may declare a canvas smaller than its geometry.
    private static bool StaysInsideItsCanvas(IReadOnlyList<OfficePathCommand> commands, double width, double height,
        IReadOnlyList<OfficePoint>? points = null) {
        const double Tolerance = 0.001D;
        bool Inside(OfficePoint point) => point.X >= -Tolerance && point.Y >= -Tolerance &&
            point.X <= width + Tolerance && point.Y <= height + Tolerance;
        if (points != null) {
            foreach (OfficePoint point in points) {
                if (!Inside(point)) return false;
            }
        }
        foreach (OfficePathCommand command in commands) {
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
