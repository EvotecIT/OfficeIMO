namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    internal const int MaximumCachedColorGlyphImages = 128;
    internal const long MaximumCachedColorGlyphPixelBytes = 16L * 1024 * 1024;
    private const int MinimumGlyphDrawingPixels = 32;
    private const int MaximumGlyphDrawingPixels = 1024;

    // Decoded PNG glyphs and rendered glyph drawings, least recently used first. The key is the font's shared PNG array
    // or drawing, so a glyph the font cache evicts and reads again decodes again, and this cache drops the old entry in
    // its turn. A drawing is kept for each size it was rendered at; a PNG has size 0.
    private LinkedList<((object Source, int Size) Key, OfficeRasterImage? Image, long Bytes)>? _colorGlyphImageOrder;
    private Dictionary<(object Source, int Size), LinkedListNode<((object Source, int Size) Key, OfficeRasterImage? Image, long Bytes)>>? _colorGlyphImages;
    private long _colorGlyphImageBytes;

    /// <summary>The number of decoded color glyph images this canvas retains.</summary>
    internal int CachedColorGlyphImageCount => _colorGlyphImages?.Count ?? 0;

    /// <summary>The decoded pixel bytes of the color glyph images this canvas retains.</summary>
    internal long CachedColorGlyphImageBytes => _colorGlyphImageBytes;

    // A COLR layer is filled; the picture of a PNG or vector glyph is drawn through its box, which arrives as one
    // contour (top-left, top-right, bottom-right, bottom-left) so text scaling, slant and rotation move it.
    private void PaintColorGlyphLayer(OfficeColorGlyphContours layer, double boldOffset) {
        if (layer.Bitmap == null) {
            FillTextContours(layer.Contours, layer.Color, boldOffset);
            return;
        }
        IReadOnlyList<List<OfficePoint>> painted = TransformPositionedGlyphContours(layer.Contours);
        if (_textInkObserver != null) {
            // A picture has a box but no outline, so it cannot be part of outlined paint.
            ReportTextInk(_capturesTextPaint ? null : painted, layer.Color);
            return;
        }
        if (painted.Count == 0 || painted[0].Count < 4) return;
        OfficePoint origin = painted[0][0], right = painted[0][1], down = painted[0][3];
        double pixels = Math.Max(Distance(origin, right), Distance(origin, down)) * Math.Max(CoordinateScaleX, CoordinateScaleY);
        OfficeRasterImage? image = GetColorGlyphImage(layer.Bitmap, pixels);
        if (image == null || image.Width <= 0 || image.Height <= 0) return;
        var transform = new OfficeTransform(
            (right.X - origin.X) / image.Width, (right.Y - origin.Y) / image.Width,
            (down.X - origin.X) / image.Height, (down.Y - origin.Y) / image.Height,
            origin.X, origin.Y);
        DrawAffineImage(image, transform, 1D, interpolate: true);
    }

    private static double Distance(OfficePoint first, OfficePoint second) =>
        Math.Sqrt((second.X - first.X) * (second.X - first.X) + (second.Y - first.Y) * (second.Y - first.Y));

    // A glyph's picture is shared by every use of the glyph, so it is decoded once and kept while recently used,
    // within both an entry and a decoded-pixel budget. A drawing is rendered at the next power of two of its painted size.
    private OfficeRasterImage? GetColorGlyphImage(OfficeBitmapGlyphImage glyph, double pixels) {
        int size = 0;
        if (glyph.Drawing != null) {
            size = MinimumGlyphDrawingPixels;
            while (size < pixels && size < MaximumGlyphDrawingPixels) size *= 2;
        }
        (object Source, int Size) key = (glyph.Drawing ?? (object)glyph.Png, size);
        _colorGlyphImages ??= new Dictionary<(object Source, int Size), LinkedListNode<((object Source, int Size) Key, OfficeRasterImage? Image, long Bytes)>>(SameSource.Instance);
        _colorGlyphImageOrder ??= new LinkedList<((object Source, int Size) Key, OfficeRasterImage? Image, long Bytes)>();
        if (_colorGlyphImages.TryGetValue(key, out var cached)) {
            _colorGlyphImageOrder.Remove(cached);
            _colorGlyphImageOrder.AddLast(cached);
            return cached.Value.Image;
        }
        OfficeRasterImage? image;
        try {
            image = glyph.Drawing is OfficeDrawing drawing
                ? OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                    Scale = size / Math.Max(drawing.Width, drawing.Height), Background = OfficeColor.Transparent, CancellationToken = _cancellationToken
                })
                : OfficeRasterImageDecoder.Decode(glyph.Png);
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException or NotSupportedException or ArgumentException) {
            image = null;
        }
        long bytes = image == null ? 0L : (long)image.Width * image.Height * 4L;
        // An image larger than the whole budget is drawn but not kept.
        if (bytes > MaximumCachedColorGlyphPixelBytes) return image;
        while (_colorGlyphImageOrder.First != null &&
            (_colorGlyphImages.Count >= MaximumCachedColorGlyphImages || _colorGlyphImageBytes + bytes > MaximumCachedColorGlyphPixelBytes)) {
            var oldest = _colorGlyphImageOrder.First;
            _colorGlyphImageOrder.RemoveFirst();
            _colorGlyphImages.Remove(oldest.Value.Key);
            _colorGlyphImageBytes -= oldest.Value.Bytes;
        }
        _colorGlyphImages[key] = _colorGlyphImageOrder.AddLast((key, image, bytes));
        _colorGlyphImageBytes += bytes;
        return image;
    }

    private sealed class SameSource : IEqualityComparer<(object Source, int Size)> {
        internal static readonly SameSource Instance = new();
        public bool Equals((object Source, int Size) x, (object Source, int Size) y) => ReferenceEquals(x.Source, y.Source) && x.Size == y.Size;
        public int GetHashCode((object Source, int Size) key) =>
            unchecked(System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(key.Source) * 397 ^ key.Size);
    }
}
