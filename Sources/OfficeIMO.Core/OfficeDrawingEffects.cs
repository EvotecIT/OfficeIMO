namespace OfficeIMO.Drawing;

/// <summary>
/// Shadows, glows and soft edges of everything a drawing paints together, for content that is more than one shape with an
/// opaque fill. They follow the opacity of the content, so what shines through also casts a lighter shadow.
/// </summary>
internal static class OfficeDrawingEffects {
    private const double PixelsPerSigma = 3D;
    private const double MaximumPixelsPerUnit = 4D;

    /// <summary>
    /// Adds the silhouette of <paramref name="content"/> in one color, moved by <paramref name="placement"/>, then grown by
    /// <paramref name="spread"/> and blurred with the standard deviation <paramref name="sigma"/>.
    /// </summary>
    internal static void AddHalo(OfficeDrawing target, OfficeDrawing content, OfficeTransform placement, double spread, double sigma,
        OfficeColor color, double opacity, CancellationToken cancellationToken = default) {
        if (!TryRenderCoverage(content, placement, spread, sigma, cancellationToken, out Coverage coverage)) return;
        AddCoverage(target, coverage, color, opacity);
    }

    private static void AddCoverage(OfficeDrawing target, Coverage coverage, OfficeColor color, double opacity) {
        var image = new OfficeDrawing(coverage.Width, coverage.Height);
        image.AddImage(coverage.ToPng(color), "image/png", new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, coverage.Width, coverage.Height)),
            new OfficeDrawingImageOptions { Opacity = Math.Max(0D, Math.Min(1D, opacity * color.A / 255D)), Decorative = true });
        target.AddDrawingForClippedRendering(image, coverage.X, coverage.Y, null);
    }

    /// <summary>Darkens the content where the moved and blurred silhouette leaves it uncovered.</summary>
    internal static void AddInnerShadow(OfficeDrawing target, OfficeDrawing content, OfficeTransform placement, double sigma,
        OfficeColor color, double opacity, CancellationToken cancellationToken = default) {
        // Both silhouettes need the same pixels, so the moved one is drawn into the area of the one in place.
        if (Measure(content) is not { } area ||
            !TryRenderCoverage(content, OfficeTransform.Identity, 0D, 0D, cancellationToken, out Coverage inside, area, sigma) ||
            !TryRenderCoverage(content, placement, 0D, sigma, cancellationToken, out Coverage moved, area, sigma)) return;
        inside.Exclude(moved);
        AddCoverage(target, inside, color, opacity);
    }

    /// <summary>Adds the content with edges that fade out from <paramref name="inset"/> inside its silhouette.</summary>
    internal static void AddSoftened(OfficeDrawing target, OfficeDrawing content, double inset, double sigma, CancellationToken cancellationToken = default) {
        if (!TryRenderCoverage(content, OfficeTransform.Identity, -inset, sigma, cancellationToken, out Coverage coverage)) return;
        coverage.Normalize();
        var mask = new OfficeDrawing(coverage.Width, coverage.Height);
        mask.AddImage(coverage.ToPng(OfficeColor.White), "image/png", new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, coverage.Width, coverage.Height)),
            new OfficeDrawingImageOptions { Decorative = true });
        var canvas = new OfficeDrawing(coverage.Width, coverage.Height);
        canvas.AddDrawingForClippedRendering(content, -coverage.X, -coverage.Y, null);
        target.AddEffectDrawing(canvas, OfficeTransform.Translate(coverage.X, coverage.Y), OfficeBlendMode.Normal, new OfficeDrawingSoftMask(mask));
    }

    /// <summary>Adds the content turned or mirrored as a whole. Paint beyond its frame is kept.</summary>
    internal static void AddTransformed(OfficeDrawing target, OfficeDrawing content, OfficeTransform transform) {
        if (Measure(content) is not { } bounds) return;
        var canvas = new OfficeDrawing(bounds.Right - bounds.Left, bounds.Bottom - bounds.Top);
        canvas.AddDrawingForClippedRendering(content, -bounds.Left, -bounds.Top, null);
        target.AddEffectDrawing(canvas, OfficeTransform.Translate(bounds.Left, bounds.Top).Then(transform));
    }

    private static bool TryRenderCoverage(OfficeDrawing content, OfficeTransform placement, double spread, double sigma,
        CancellationToken cancellationToken, out Coverage coverage, (double Left, double Top, double Right, double Bottom)? area = null, double? densitySigma = null) {
        coverage = default;
        if (Measure(content) is not { } source) return false;
        (double left, double top, double right, double bottom) = area ?? placement.TransformRectangleBounds(source.Left, source.Top, source.Right - source.Left, source.Bottom - source.Top);
        double detail = densitySigma ?? sigma;
        double density = detail > 0D ? Math.Min(MaximumPixelsPerUnit, PixelsPerSigma / detail) : MaximumPixelsPerUnit;
        double margin = Math.Max(0D, spread) + 3D * detail + 1D;
        left -= margin; top -= margin; right += margin; bottom += margin;
        double surface = (right - left) * (bottom - top);
        if (!(surface > 0D) || double.IsInfinity(surface)) return false;
        density = Math.Min(density, Math.Sqrt(OfficeBlurredShapeEffect.MaxRasterPixels / surface) * 0.99D);
        int width = (int)Math.Ceiling((right - left) * density), height = (int)Math.Ceiling((bottom - top) * density);
        if (width < 1 || height < 1 || (long)width * height > OfficeBlurredShapeEffect.MaxRasterPixels) return false;

        var canvas = new OfficeDrawing(width / density, height / density);
        if (placement.Equals(OfficeTransform.Identity)) canvas.AddDrawingForClippedRendering(content, -left, -top, null);
        else AddTransformed(canvas, content, placement.Then(OfficeTransform.Translate(-left, -top)));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(canvas, new OfficeDrawingRasterRenderOptions { Scale = density, CancellationToken = cancellationToken });
        width = raster.Width; height = raster.Height;
        var alpha = new byte[width * height];
        byte[] pixels = raster.PixelBuffer;
        for (int i = 0; i < alpha.Length; i++) alpha[i] = pixels[i * 4 + 3];
        if (spread != 0D) alpha = Spread(alpha, width, height, spread * density, cancellationToken);
        if (sigma > 0D) alpha = OfficeRasterFilters.GaussianBlurCoverage(alpha, width, height, sigma * density, cancellationToken);
        coverage = new Coverage(alpha, width, height, left, top, density);
        return true;
    }

    /// <summary>Takes the highest value within a round reach, or for a negative reach the lowest one.</summary>
    private static byte[] Spread(byte[] source, int width, int height, double reach, CancellationToken cancellationToken) {
        bool grow = reach > 0D;
        reach = Math.Abs(reach);
        int rows = (int)reach;
        var result = (byte[])source.Clone();
        for (int dy = -rows; dy <= rows; dy++) {
            cancellationToken.ThrowIfCancellationRequested();
            int columns = (int)Math.Sqrt(reach * reach - dy * dy);
            for (int y = 0; y < height; y++) {
                int from = y + dy;
                for (int x = 0; x < width; x++) {
                    byte value = result[y * width + x];
                    if (from < 0 || from >= height) {
                        if (!grow) result[y * width + x] = 0;
                        continue;
                    }
                    for (int sx = Math.Max(0, x - columns), end = Math.Min(width - 1, x + columns); sx <= end; sx++) {
                        byte near = source[from * width + sx];
                        if (grow ? near > value : near < value) value = near;
                    }
                    result[y * width + x] = value;
                }
            }
        }
        return result;
    }

    /// <summary>A rectangle that holds what the drawing paints, or null when it paints nothing.</summary>
    private static (double Left, double Top, double Right, double Bottom)? Measure(OfficeDrawing drawing) {
        double left = double.PositiveInfinity, top = double.PositiveInfinity, right = double.NegativeInfinity, bottom = double.NegativeInfinity;
        void Include((double Left, double Top, double Right, double Bottom) box) {
            left = Math.Min(left, box.Left); top = Math.Min(top, box.Top); right = Math.Max(right, box.Right); bottom = Math.Max(bottom, box.Bottom);
        }
        foreach (OfficeDrawingElement element in drawing.Elements) {
            switch (element) {
                case OfficeDrawingShape positioned:
                    Include(MeasureShape(positioned));
                    break;
                case OfficeDrawingImage image:
                    Include(image.Projection.GetDestinationBounds());
                    break;
                case OfficeDrawingGroup group:
                    // The clip bounds what its content paints, except for points of a path outside its own frame.
                    (double x0, double y0, double x1, double y1) = (0D, 0D, group.ClipPath.Width, group.ClipPath.Height);
                    foreach (OfficePathCommand command in group.ClipPath.Commands) {
                        if (command.Kind == OfficePathCommandKind.Close) continue;
                        x0 = Math.Min(x0, command.Point.X); y0 = Math.Min(y0, command.Point.Y); x1 = Math.Max(x1, command.Point.X); y1 = Math.Max(y1, command.Point.Y);
                    }
                    var clip = (Left: group.X + x0, Top: group.Y + y0, Right: group.X + x1, Bottom: group.Y + y1);
                    Include(group.FrameTransform is { HasTransform: true } frame
                        ? frame.CreateDestinationTransform().TransformRectangleBounds(clip.Left, clip.Top, clip.Right - clip.Left, clip.Bottom - clip.Top) : clip);
                    break;
                case OfficeDrawingEffectGroup effect:
                    Include(effect.Transform.TransformRectangleBounds(0D, 0D, effect.InnerDrawing.Width, effect.InnerDrawing.Height));
                    break;
                case OfficeDrawingText text:
                    Include(Turned(text.X, text.Y, text.Width, text.Height, text.RotationDegrees, text.RotationCenterX, text.RotationCenterY));
                    break;
                case OfficeDrawingRichText text:
                    Include(Turned(text.X, text.Y, text.Width, text.Height, text.RotationDegrees, text.RotationCenterX, text.RotationCenterY));
                    break;
                case OfficeDrawingLink:
                    break;
                default:
                    Include((0D, 0D, drawing.Width, drawing.Height));
                    break;
            }
        }
        return right > left && bottom > top ? (left, top, right, bottom) : null;

        static (double Left, double Top, double Right, double Bottom) Turned(double x, double y, double width, double height, double degrees, double centerX, double centerY) =>
            new OfficeImageFrameTransform(degrees, centerX, centerY).CreateDestinationTransform().TransformRectangleBounds(x, y, width, height);
    }

    private static (double Left, double Top, double Right, double Bottom) MeasureShape(OfficeDrawingShape positioned) {
        OfficeShape shape = positioned.Shape;
        double left = 0D, top = 0D, right = shape.Width, bottom = shape.Height;
        void Include(OfficePoint point) { left = Math.Min(left, point.X); top = Math.Min(top, point.Y); right = Math.Max(right, point.X); bottom = Math.Max(bottom, point.Y); }
        foreach (OfficePoint point in shape.Points) Include(point);
        foreach (OfficePathCommand command in shape.PathCommands) {
            if (command.Kind == OfficePathCommandKind.Close) continue;
            Include(command.Point);
            if (command.Kind == OfficePathCommandKind.LineTo || command.Kind == OfficePathCommandKind.MoveTo) continue;
            Include(command.ControlPoint1);
            if (command.Kind == OfficePathCommandKind.CubicBezierTo) Include(command.ControlPoint2);
        }
        double reach = shape.StrokeColor.HasValue || shape.StrokeGradient != null || shape.StrokeRadialGradient != null
            ? shape.StrokeWidth / 2D * (shape.StrokeLineJoin is null or OfficeStrokeLineJoin.Miter ? shape.StrokeMiterLimit : 1.5D) : 0D;
        reach = Math.Max(reach, Math.Max(MarkerReach(shape.StrokeStartMarker), MarkerReach(shape.StrokeEndMarker)));
        left -= reach; top -= reach; right += reach; bottom += reach;
        if (shape.Glow is { } glow) { left -= glow.Radius; top -= glow.Radius; right += glow.Radius; bottom += glow.Radius; }
        var box = (shape.Transform ?? OfficeTransform.Identity).TransformRectangleBounds(left, top, right - left, bottom - top);
        if (shape.Shadow is { } shadow) {
            double blur = shadow.BlurRadius * 1.5D + Math.Max(0D, shadow.SpreadRadius);
            box = (Math.Min(box.Left, box.Left + shadow.OffsetX - blur), Math.Min(box.Top, box.Top + shadow.OffsetY - blur),
                Math.Max(box.Right, box.Right + shadow.OffsetX + blur), Math.Max(box.Bottom, box.Bottom + shadow.OffsetY + blur));
        }
        return (positioned.X + box.Left, positioned.Y + box.Top, positioned.X + box.Right, positioned.Y + box.Bottom);

        static double MarkerReach(OfficeLineMarker? marker) => marker == null ? 0D : marker.Width / 2D + marker.Length;
    }

    private struct Coverage {
        private readonly byte[] _alpha;
        private readonly int _width, _height;

        internal Coverage(byte[] alpha, int width, int height, double x, double y, double density) {
            _alpha = alpha; _width = width; _height = height;
            X = x; Y = y; Width = width / density; Height = height / density;
        }

        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }

        /// <summary>Gives the inside of transparent content full strength, as a mask multiplies what it already has.</summary>
        internal void Normalize() {
            int highest = 0;
            foreach (byte value in _alpha) highest = Math.Max(highest, value);
            if (highest is 0 or 255) return;
            for (int i = 0; i < _alpha.Length; i++) _alpha[i] = (byte)(_alpha[i] * 255 / highest);
        }

        internal void Exclude(Coverage other) {
            for (int i = 0; i < _alpha.Length && i < other._alpha.Length; i++) _alpha[i] = (byte)(_alpha[i] * (255 - other._alpha[i]) / 255);
        }

        internal byte[] ToPng(OfficeColor color) {
            var image = new OfficeRasterImage(_width, _height);
            byte[] pixels = image.PixelBuffer;
            for (int i = 0, offset = 0; i < _alpha.Length; i++, offset += 4) {
                pixels[offset] = color.R; pixels[offset + 1] = color.G; pixels[offset + 2] = color.B; pixels[offset + 3] = _alpha[i];
            }
            return image.ToBytes(OfficeImageExportFormat.Png);
        }
    }
}
