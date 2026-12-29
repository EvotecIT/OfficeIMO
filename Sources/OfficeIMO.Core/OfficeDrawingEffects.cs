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
        if (!TryRenderCoverage(content, OfficeTransform.Identity, -inset, sigma, cancellationToken, out Coverage coverage, solid: true)) return;
        var mask = new OfficeDrawing(coverage.Width, coverage.Height);
        mask.AddImage(coverage.ToPng(OfficeColor.White), "image/png", new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, coverage.Width, coverage.Height)),
            new OfficeDrawingImageOptions { Decorative = true });
        var canvas = new OfficeDrawing(coverage.Width, coverage.Height);
        canvas.AddDrawingForClippedRendering(content, -coverage.X, -coverage.Y, null);
        target.AddEffectDrawing(canvas, OfficeTransform.Translate(coverage.X, coverage.Y), OfficeBlendMode.Normal, new OfficeDrawingSoftMask(mask));
    }

    /// <summary>Adds the content with a raised edge that follows its silhouette. The light also falls on the flat part.</summary>
    internal static void AddBeveled(OfficeDrawing target, OfficeDrawing content, OfficeBevel bevel, IOfficeRasterImageCodec? imageCodec = null,
        ICollection<OfficeDiagnostic>? diagnostics = null, string? source = null, CancellationToken cancellationToken = default, OfficeTransform? later = null) {
        // The margin leaves room to read the direction of the outermost edge.
        double margin = 1D + Math.Min(bevel.Width, content.Width + content.Height) / 12D;
        if (!TryRender(content, OfficeTransform.Identity, margin, 0D, cancellationToken, out OfficeRasterImage raster, out double left, out double top, out double density,
            imageCodec: imageCodec, diagnostics: diagnostics, source: source)) {
            target.AddDrawingForClippedRendering(content, 0D, 0D, null);
            return;
        }
        int width = raster.Width, height = raster.Height;
        byte[] pixels = raster.PixelBuffer;
        float[] depth = MeasureDepth(pixels, width, height, cancellationToken);
        // The direction of the edge is read over a distance that hides the rounding to pixels and is short next to the bevel.
        int reach = Math.Max(1, Math.Min(8, (int)(bevel.Width * density / 12D)));
        OfficeTransform turn = later ?? OfficeTransform.Identity;
        OfficeBevel.Light(0D, 0D, 0D, out double flatShare, out double flatShine);
        for (int y = 0, i = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++, i++) {
                if (pixels[i * 4 + 3] == 0) continue;
                double share = flatShare, shine = flatShine, rise = bevel.RiseAt(depth[i] / density);
                if (rise != 0D && x >= reach && y >= reach && x < width - reach && y < height - reach) {
                    double outX = depth[i - reach] - depth[i + reach], outY = depth[i - reach * width] - depth[i + reach * width], length = Math.Sqrt(outX * outX + outY * outY);
                    // Opposite edges meet where the depth no longer changes.
                    if (length > 0.2D * reach) OfficeBevel.Light(rise, (turn.M11 * outX + turn.M21 * outY) / length, (turn.M12 * outX + turn.M22 * outY) / length, out share, out shine);
                }
                for (int channel = i * 4; channel < i * 4 + 3; channel++) pixels[channel] = (byte)Math.Max(0D, Math.Min(255D, Math.Round(pixels[channel] * share + shine)));
            }
        }
        var image = new OfficeDrawing(width / density, height / density);
        image.AddImage(raster.ToBytes(OfficeImageExportFormat.Png), "image/png", new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, image.Width, image.Height)),
            new OfficeDrawingImageOptions { Decorative = true });
        target.AddDrawingForClippedRendering(image, left, top, null);
    }

    /// <summary>How many pixels each pixel lies inside the silhouette, smoothed so that the direction of the edge can be read from it.</summary>
    private static float[] MeasureDepth(byte[] pixels, int width, int height, CancellationToken cancellationToken) {
        var alpha = new byte[width * height];
        for (int i = 0; i < alpha.Length; i++) alpha[i] = pixels[i * 4 + 3];
        byte[] inside = HighestNeighbour(alpha, width, height);
        var depth = new float[alpha.Length];
        FindNearest(width, height, i => alpha[i] == 0 || alpha[i] < inside[i] - 2, cancellationToken, (i, site, distance) =>
            depth[i] = alpha[i] == 0 ? 0F : (float)Math.Max(0D, distance + (inside[site] == 0 ? 0D : alpha[site] / (double)inside[site]) - 0.5D));
        var smooth = new float[depth.Length];
        for (int pass = 0; pass < 2; pass++) {
            for (int y = 1; y < height - 1; y++)
                for (int i = y * width + 1, end = i + width - 2; i < end; i++)
                    smooth[i] = (4F * depth[i] + 2F * (depth[i - 1] + depth[i + 1] + depth[i - width] + depth[i + width])
                        + depth[i - width - 1] + depth[i - width + 1] + depth[i + width - 1] + depth[i + width + 1]) / 16F;
            (depth, smooth) = (smooth, depth);
        }
        return depth;
    }

    /// <summary>Adds the content turned or mirrored as a whole. Paint beyond its frame is kept.</summary>
    internal static void AddTransformed(OfficeDrawing target, OfficeDrawing content, OfficeTransform transform) {
        if (Measure(content) is not { } bounds) return;
        var canvas = new OfficeDrawing(bounds.Right - bounds.Left, bounds.Bottom - bounds.Top);
        canvas.AddDrawingForClippedRendering(content, -bounds.Left, -bounds.Top, null);
        target.AddEffectDrawing(canvas, OfficeTransform.Translate(bounds.Left, bounds.Top).Then(transform));
    }

    private static bool TryRenderCoverage(OfficeDrawing content, OfficeTransform placement, double spread, double sigma,
        CancellationToken cancellationToken, out Coverage coverage, (double Left, double Top, double Right, double Bottom)? area = null, double? densitySigma = null, bool solid = false) {
        coverage = default;
        double detail = densitySigma ?? sigma;
        if (!TryRender(content, placement, Math.Max(0D, spread) + 3D * detail + 1D, detail, cancellationToken, out OfficeRasterImage raster, out double left, out double top, out double density, area)) return false;
        int width = raster.Width, height = raster.Height;
        var alpha = new byte[width * height];
        byte[] pixels = raster.PixelBuffer;
        for (int i = 0; i < alpha.Length; i++) alpha[i] = solid && pixels[i * 4 + 3] > 0 ? (byte)255 : pixels[i * 4 + 3];
        if (spread != 0D) alpha = Spread(alpha, width, height, spread * density, cancellationToken);
        if (sigma > 0D) alpha = OfficeRasterFilters.GaussianBlurCoverage(alpha, width, height, sigma * density, cancellationToken);
        coverage = new Coverage(alpha, width, height, left, top, density);
        return true;
    }

    /// <summary>Draws the placed content with a margin, at the density that a blur of <paramref name="detail"/> needs.</summary>
    private static bool TryRender(OfficeDrawing content, OfficeTransform placement, double margin, double detail, CancellationToken cancellationToken,
        out OfficeRasterImage raster, out double left, out double top, out double density, (double Left, double Top, double Right, double Bottom)? area = null,
        IOfficeRasterImageCodec? imageCodec = null, ICollection<OfficeDiagnostic>? diagnostics = null, string? source = null) {
        raster = null!;
        left = top = density = 0D;
        if (Measure(content) is not { } bounds) return false;
        (left, top, double right, double bottom) = area ?? placement.TransformRectangleBounds(bounds.Left, bounds.Top, bounds.Right - bounds.Left, bounds.Bottom - bounds.Top);
        density = detail > 0D ? Math.Min(MaximumPixelsPerUnit, PixelsPerSigma / detail) : MaximumPixelsPerUnit;
        left -= margin; top -= margin; right += margin; bottom += margin;
        double surface = (right - left) * (bottom - top);
        if (!(surface > 0D) || double.IsInfinity(surface)) return false;
        density = Math.Min(density, Math.Sqrt(OfficeBlurredShapeEffect.MaxRasterPixels / surface) * 0.99D);
        int width = (int)Math.Ceiling((right - left) * density), height = (int)Math.Ceiling((bottom - top) * density);
        if (width < 1 || height < 1 || (long)width * height > OfficeBlurredShapeEffect.MaxRasterPixels) return false;

        var canvas = new OfficeDrawing(width / density, height / density) { TextShapingProvider = content.TextShapingProvider, TextShapingLanguage = content.TextShapingLanguage };
        if (placement.Equals(OfficeTransform.Identity)) canvas.AddDrawingForClippedRendering(content, -left, -top, null);
        else AddTransformed(canvas, content, placement.Then(OfficeTransform.Translate(-left, -top)));
        raster = OfficeDrawingRasterRenderer.Render(canvas, new OfficeDrawingRasterRenderOptions {
            Scale = density, ImageCodec = imageCodec, DiagnosticSink = diagnostics, DiagnosticSource = source, CancellationToken = cancellationToken
        });
        return true;
    }

    /// <summary>
    /// Grows the covered area by a round reach, or shrinks it by a negative one. The time does not depend on the reach:
    /// every pixel takes the opacity of the nearest covered one, as far as the distance to it allows.
    /// </summary>
    private static byte[] Spread(byte[] source, int width, int height, double reach, CancellationToken cancellationToken) {
        if (reach > 0D) return Grow(source, width, height, reach, cancellationToken);
        byte[] uncovered = Array.ConvertAll(source, value => (byte)(255 - value));
        return Array.ConvertAll(Grow(uncovered, width, height, -reach, cancellationToken), value => (byte)(255 - value));
    }

    private static byte[] Grow(byte[] source, int width, int height, double reach, CancellationToken cancellationToken) {
        // An edge pixel is partly covered by content whose opacity its neighbours show.
        byte[] inside = HighestNeighbour(source, width, height);
        var highest = new int[OpacityLevels];
        foreach (byte value in inside) if (value > 0) highest[value * OpacityLevels / 256] = Math.Max(highest[value * OpacityLevels / 256], value);
        var result = (byte[])source.Clone();
        // Where opacities differ, the strongest one within the reach counts, so each level grows from all pixels at least as opaque.
        for (int level = 0; level < OpacityLevels; level++) {
            if (highest[level] == 0) continue;
            int lowest = Math.Max(1, (level * 256 + OpacityLevels - 1) / OpacityLevels);
            GrowLevel(source, inside, result, width, height, reach, lowest, highest[level], cancellationToken);
        }
        return result;
    }

    private const int OpacityLevels = 8;

    private static byte[] HighestNeighbour(byte[] source, int width, int height) {
        var rows = new byte[source.Length];
        var result = new byte[source.Length];
        for (int i = 0; i < source.Length; i++) {
            int x = i % width;
            rows[i] = Math.Max(source[i], Math.Max(x > 0 ? source[i - 1] : (byte)0, x < width - 1 ? source[i + 1] : (byte)0));
        }
        for (int i = 0; i < source.Length; i++)
            result[i] = Math.Max(rows[i], Math.Max(i >= width ? rows[i - width] : (byte)0, i < source.Length - width ? rows[i + width] : (byte)0));
        return result;
    }

    // The distance to the nearest pixel of a level and the coverage of that pixel give the coverage at the new edge.
    private static void GrowLevel(byte[] source, byte[] inside, byte[] result, int width, int height, double reach, int lowest, int opacity, CancellationToken cancellationToken) =>
        FindNearest(width, height, index => source[index] > 0 && inside[index] >= lowest, cancellationToken, (index, site, distance) => {
            double covered = Math.Min(1D, reach + Math.Min(1D, source[site] / (double)opacity) - distance);
            if (covered > 0D) result[index] = Math.Max(result[index], (byte)Math.Round(opacity * covered));
        });

    /// <summary>
    /// Finds the nearest site for each pixel, first within its column and then, as the lowest of the parabolas the
    /// columns give, within its row. Reports the pixel, its site and the distance between them.
    /// </summary>
    private static void FindNearest(int width, int height, Func<int, bool> isSite, CancellationToken cancellationToken, Action<int, int, double> found) {
        const int none = -1;
        var nearestRow = new int[width * height];
        for (int x = 0; x < width; x++) {
            int row = none;
            for (int y = 0, i = x; y < height; y++, i += width) nearestRow[i] = isSite(i) ? row = y : row;
            row = none;
            for (int y = height - 1, i = (height - 1) * width + x; y >= 0; y--, i -= width) {
                if (nearestRow[i] == y) row = y;
                else if (row != none && (nearestRow[i] == none || row - y < y - nearestRow[i])) nearestRow[i] = row;
            }
        }

        var column = new int[width];
        var from = new double[width + 1];
        for (int y = 0, start = 0; y < height; y++, start += width) {
            cancellationToken.ThrowIfCancellationRequested();
            double Rise(int x) { double rise = nearestRow[start + x] - y; return rise * rise; }
            int last = -1;
            for (int x = 0; x < width; x++) {
                if (nearestRow[start + x] == none) continue;
                double meet = double.NegativeInfinity;
                while (last >= 0) {
                    int other = column[last];
                    meet = (Rise(x) + (double)x * x - Rise(other) - (double)other * other) / (2D * (x - other));
                    if (meet > from[last]) break;
                    last--;
                    meet = double.NegativeInfinity;
                }
                column[++last] = x;
                from[last] = meet;
            }
            if (last < 0) continue;
            for (int x = 0, k = 0; x < width; x++) {
                while (k < last && from[k + 1] < x) k++;
                double run = x - column[k];
                found(start + x, nearestRow[start + column[k]] * width + column[k], Math.Sqrt(run * run + Rise(column[k])));
            }
        }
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
