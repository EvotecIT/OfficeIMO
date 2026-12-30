namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingRasterRenderer {
    private static void RenderImagePattern(
        OfficeRasterCanvas canvas,
        OfficeDrawingImagePattern pattern,
        double scale,
        IOfficeRasterImageCodec? imageCodec,
        long maximumRasterPixels,
        System.Threading.CancellationToken cancellationToken) {
        if (pattern.Opacity <= 0D) return;
        cancellationToken.ThrowIfCancellationRequested();
        OfficeImagePatternLayout layout = pattern.Layout.Scale(scale);
        OfficeImagePlacement area = layout.Area;
        using var clip = canvas.PushClipRectangle(area.X, area.Y, area.Width, area.Height);
        if (!canvas.HasVisibleClipBounds) return;
        var placements = layout.GetTilePlacements(pattern.MaxTileCount);
        bool visibleTile = false;
        foreach (OfficeImagePlacement placement in placements) {
            cancellationToken.ThrowIfCancellationRequested();
            if (canvas.IntersectsVisibleSurface(new OfficeImageProjection(placement).CreateUnitSquareTransform(), 1D, 1D, includePartialCoverage: false)) {
                visibleTile = true;
                break;
            }
        }
        if (!visibleTile) return;
        (double targetWidth, double targetHeight) = GetImageTargetSize(canvas, new OfficeImageProjection(layout.Tile), 1D);
        long consumedPixels = canvas.TransformedTextBudget.IntermediatePixels;
        if (!TryDecodeImage(
                pattern.EncodedBytes,
                pattern.ContentType,
                targetWidth,
                targetHeight,
                imageCodec,
                canvas.TextShapingProvider,
                canvas.TextShapingLanguage,
                canvas.DiagnosticSink,
                canvas.DiagnosticSource,
                canvas.TransformedTextBudget,
                canvas.ImageCache,
                maximumRasterPixels,
                pattern.Opacity < 1D,
                true,
                cancellationToken,
                out OfficeRasterImage? image, out bool reduced) ||
            image == null) {
            return;
        }

        if (pattern.Opacity < 1D) {
            canvas.ChargeIntermediateSurfacePixels((long)image.Width * image.Height, maximumRasterPixels);
            image = ApplyImageOpacity(image, pattern.Opacity);
        }

        long sourcePixels = canvas.TransformedTextBudget.IntermediatePixels;
        foreach (OfficeImagePlacement tile in placements) {
            cancellationToken.ThrowIfCancellationRequested();
            // Pattern boundaries select pixel centres while the tile contents keep
            // bilinear filtering, matching the continuous vector-pattern route.
            canvas.DrawAffineImage(image, new OfficeTransform(tile.Width / image.Width, 0D, 0D,
                tile.Height / image.Height, tile.X, tile.Y), 1D, interpolate: true, antialiasBoundary: false);
            ReleaseImage(canvas.TransformedTextBudget, sourcePixels, reduced, (long)image.Width * image.Height);
        }
        ReleaseImage(canvas.TransformedTextBudget, consumedPixels, reduced);
    }
}
