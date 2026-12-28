using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // An untrusted page can nest and repeat effects, so both one raster and the sum of all rasters stay bounded.
    private const double MaximumEffectRasterPixels = 4_000_000D;
    internal const double MaximumEffectDocumentPixels = 64_000_000D;
    // Recolouring keeps the resolution of a picture, so photos larger than a drawn effect are allowed.
    private const double MaximumMappedImagePixels = 16_000_000D;
    private const double EffectRasterScale = 2D;
    private double _effectPixels;
    // Mask transforms depend only on the source pixels and the static mask function, never the box size.
    private readonly Dictionary<(byte[] Bytes, Func<OfficeColor, OfficeColor> Map), (byte[] Png, double Pixels)> _maskImages = new();
    private double _cachedMaskPixels;

    private byte[]? MapMaskPixels(byte[] bytes, Func<OfficeColor, OfficeColor> map, string source) {
        CheckCancellation();
        if (_maskImages.TryGetValue((bytes, map), out var cached)) {
            // Reuse the work, but charge each placement against the current layout just as on a cache miss.
            if (TryReserveEffectPixels(cached.Pixels, reused: true)) return cached.Png;
            ReportUndrawnEffect("A CSS mask exceeded the layout pixel allowance and was used unchanged.", source, "image");
            return null;
        }

        double before = _effectPixels;
        byte[]? png = MapImagePixels(bytes, map, source);
        double pixels = _effectPixels - before;
        if (png != null && _cachedMaskPixels + pixels <= MaximumEffectDocumentPixels) {
            _maskImages.Add((bytes, map), (png, pixels));
            _cachedMaskPixels += pixels;
        }
        return png;
    }

    // Kept in its own type: only documents with raster effects need the image encoder.
    private static class MeasuredEffect {
        internal static readonly byte[] Image = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(1, 1), OfficeImageExportFormat.Png);
    }

    // Set while only the bounds of effects are needed.
    private bool _measuresEffects;
    // Set when a drawn effect was replaced by its unchanged content.
    private bool _leftEffectUndrawn;

    // The image is null while effects are only measured.
    private readonly record struct PaintRaster(OfficeRasterImage? Image, int PixelWidth, int PixelHeight, double X, double Y, double Scale);

    private bool TryReserveEffectPixels(double pixels, bool reused = false) {
        if (_effectPixels + pixels > MaximumEffectDocumentPixels) return false;
        if (!reused && !_measuresEffects && !_operationBudget.TryReserveEffectWork(pixels)) return false;
        _effectPixels += pixels;
        return true;
    }

    private double EffectRasterLimit => Math.Min(MaximumEffectRasterPixels, _options.MaxRasterPixels);

    // A long and thin bitmap grows past the limit when its short side is rounded up to whole pixels.
    private bool FitsEffectRaster(double width, double height) =>
        width > 0D && height > 0D && Math.Ceiling(width) * Math.Ceiling(height) <= EffectRasterLimit;

    /// <summary>Draws paint on a transparent bitmap that also covers <paramref name="margin"/> CSS pixels around it.</summary>
    private PaintRaster? RasterizePaint(IReadOnlyList<HtmlRenderVisual> visuals, double scale, double margin) {
        CheckCancellation();
        var bounds = HtmlRenderPage.MeasurePaint(visuals, _cancellationToken);
        double left = Math.Floor(bounds.Left - margin), top = Math.Floor(bounds.Top - margin);
        double width = Math.Ceiling(bounds.Right + margin) - left, height = Math.Ceiling(bounds.Bottom + margin) - top;
        if (!(width > 0D && height > 0D) || double.IsInfinity(width) || double.IsInfinity(height)) return null;
        scale = Math.Min(scale, Math.Sqrt(EffectRasterLimit / width / height) * 0.99D);
        if (width * scale < 1D || height * scale < 1D || !FitsEffectRaster(width * scale, height * scale) || !TryReserveEffectPixels(width * scale * height * scale)) return null;
        if (_measuresEffects) return new PaintRaster(null, (int)OfficeRasterScaleLimiter.CeilingPixels(width * scale), (int)OfficeRasterScaleLimiter.CeilingPixels(height * scale), left, top, scale);
        var page = new HtmlRenderPage(1, width, height, visuals.Select((visual, index) => visual.Translate(-left, -top, index)), fonts: _fonts);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(page.CreateDrawing(_cancellationToken), new OfficeDrawingRasterRenderOptions {
            Scale = scale,
            Background = OfficeColor.Transparent,
            ImageCodec = _options.ImageCodec,
            MaxRasterPixels = _options.MaxRasterPixels,
            CancellationToken = _cancellationToken
        });
        return new PaintRaster(image, image.Width, image.Height, left, top, scale);
    }

    private PaintRaster BlurRaster(PaintRaster raster, double deviation) {
        if (deviation <= 0D || raster.Image == null) return raster;
        OfficeRasterImage image = OfficeRasterFilters.GaussianBlur(raster.Image, Math.Max(0.1D, deviation * raster.Scale), _cancellationToken);
        // A wide blur is computed on few pixels. Enlarging it here keeps viewers from showing them as blocks.
        double enlarge = Math.Min(1D / raster.Scale, Math.Sqrt(EffectRasterLimit / image.Width / image.Height));
        if (enlarge <= 1D || !TryReserveEffectPixels(enlarge * enlarge * image.Width * image.Height)) return raster with { Image = image };
        int width = Math.Max(1, (int)Math.Round(image.Width * enlarge)), height = Math.Max(1, (int)Math.Round(image.Height * enlarge));
        image = OfficeRasterResampler.Resize(image, OfficeRasterResizeOptions.ForSize(image.Width, image.Height, width, height,
            new OfficeRasterResizeOptions { ResamplingMode = OfficeRasterResamplingMode.Bilinear }), _cancellationToken);
        return raster with { Image = image };
    }

    // The blur's cost grows with its width in pixels, and a blurred image needs no more detail than this.
    private static double BlurScale(double deviation) => Math.Min(EffectRasterScale, 6D / Math.Max(0.01D, deviation));

    private HtmlRenderImage? CreateRasterVisual(PaintRaster raster, double sourceWidth, double sourceHeight, double x, double y, string? altText, string? source) =>
        (raster.Image == null ? MeasuredEffect.Image : EncodeEffectRaster(raster.Image)) is { } png ? new(png, "image/png", x, y, sourceWidth, sourceHeight, 0, altText, source: source) : null;

    // MaxResourceBytes limits what a page loads. These bitmaps are output, and null means one exceeds the output limit.
    private byte[]? EncodeEffectRaster(OfficeRasterImage image) {
        try {
            return OfficeRasterImageEncoder.Encode(image, OfficeImageExportFormat.Png, _options.RasterEncoding, _options.MaxOutputBytes, _cancellationToken);
        } catch (OfficeLimitExceededException) {
            return null;
        }
    }

    /// <summary>Replaces the pixels of an image, or returns null when it cannot be decoded within the limits.</summary>
    private byte[]? MapImagePixels(byte[] bytes, Func<OfficeColor, OfficeColor> map, string source) {
        CheckCancellation();
        // What is left of the document's allowance is checked before the pixels are decoded.
        double remaining = MaximumEffectDocumentPixels - _effectPixels;
        if (!_measuresEffects) remaining = Math.Min(remaining, _operationBudget.RemainingEffectPixels);
        long allowance = (long)Math.Min(_options.MaxRasterPixels, Math.Min(MaximumMappedImagePixels, remaining));
        var options = new OfficeRasterDecodeOptions { ImageCodec = _options.ImageCodec, MaxDecodedPixels = Math.Max(1L, allowance) };
        if (allowance < 1L || !OfficeRasterImageDecoder.TryDecode(bytes, out OfficeRasterImage? image, options, _cancellationToken) || image == null
            || !TryReserveEffectPixels((double)image.Width * image.Height)) {
            ReportUndrawnEffect("An image could not be decoded for a CSS mask or filter and was used unchanged.", source, "image");
            return null;
        }
        byte[]? mapped = EncodeEffectRaster(OfficeRasterFilters.Map(image, (color, _, _) => color.A == 0 ? color : map(color), _cancellationToken));
        if (mapped == null) ReportUndrawnEffect("An image changed by a CSS mask or filter exceeded the output limit and was used unchanged.", source, "image");
        return mapped;
    }

    private void ReportUndrawnEffect(string message, string source, string detail) {
        _leftEffectUndrawn = true;
        AddUnsupported(HtmlRenderDiagnosticCodes.CssPropertyUnsupported, message, source, detail, OfficeConversionLossKind.Omission);
    }

    /// <summary>
    /// Keeps the text of rasterized paint searchable, selectable and accessible without showing it a second time.
    /// Link targets and bookmarks inside the paint stay with it.
    /// </summary>
    private static HtmlRenderVisual? CreateHiddenText(IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform, string? source) {
        List<HtmlRenderVisual> text = KeepText(visuals);
        if (text.Count == 0) return null;
        var bounds = ResolveSemanticBounds(text, 0.01D, 0.01D);
        return new HtmlRenderEffectGroup(bounds.X, bounds.Y, bounds.Width, bounds.Height, transform, 0D, text, 0, source);

        static List<HtmlRenderVisual> KeepText(IReadOnlyList<HtmlRenderVisual> items) {
            var kept = new List<HtmlRenderVisual>();
            foreach (HtmlRenderVisual item in items) {
                if (item is HtmlRenderText or HtmlRenderAnchorFragment or HtmlRenderNamedDestination or HtmlRenderBookmarkAnchor) kept.Add(item);
                else if (item is not HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact } && GetGroupChildren(item) is { } children
                    && KeepText(children) is { Count: > 0 } keptChildren) kept.Add(CloneGroupWithChildren(item, keptChildren));
            }
            return kept;
        }
    }

    private static string? CollectAlternativeText(IReadOnlyList<HtmlRenderVisual> visuals) {
        var texts = new List<string>();
        Visit(visuals);
        return texts.Count == 0 ? null : string.Join(" ", texts);

        void Visit(IReadOnlyList<HtmlRenderVisual> items) {
            foreach (HtmlRenderVisual item in items) {
                string? text = item is HtmlRenderImage image ? image.AltText : item is HtmlRenderDrawing drawing ? drawing.AltText : null;
                if (!string.IsNullOrWhiteSpace(text)) texts.Add(text!);
                if (GetGroupChildren(item) is { } children) Visit(children);
            }
        }
    }

    private static HtmlRenderVisual AsArtifact(HtmlRenderVisual visual, string? source) => new HtmlRenderSemanticGroup(HtmlRenderSemanticGroupRole.Artifact,
        visual.X, visual.Y, visual.Width, visual.Height, new[] { visual }, 0, source);
}
