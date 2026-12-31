using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal enum PdfImagePlacementImportDisposition {
    Import,
    SuppressInvisible,
    SuppressOutsideVisibleArea,
    SuppressUnplaced,
    OmitClippedPixels,
    OmitSoftMask,
    OmitUnsupportedBlendMode,
    OmitUnsupportedPaintEffect,
    OmitUnsupportedTransform,
    OmitUnappliedDecode,
    OmitUnresolvedTransparencyMask
}

internal readonly struct PdfImagePlacementImportAssessment {
    internal PdfImagePlacementImportAssessment(
        PdfImagePlacementImportDisposition disposition,
        double opacity,
        OfficeBlendMode blendMode,
        PdfImagePlacementCrop? crop = null) {
        Disposition = disposition;
        Opacity = opacity;
        BlendMode = blendMode;
        Crop = crop;
    }

    /// <summary>
    /// The rectangular clip that cuts into the placed image, or null when the whole image is visible.
    /// Adapters embed <see cref="PdfImagePlacementImportPolicy.TryGetVisibleImagePayload"/> and place the
    /// visible bounds, so pixels hidden by the clip never reach the output.
    /// </summary>
    internal PdfImagePlacementCrop? Crop { get; }

    /// <summary>Visible placement bounds in page user space (bottom-left origin): the crop when present, otherwise the placement.</summary>
    internal (double X, double Y, double Width, double Height) GetVisibleBounds(PdfImagePlacement placement) {
        Guard.NotNull(placement, nameof(placement));
        return Crop is { } crop
            ? (crop.X, crop.Y, crop.Width, crop.Height)
            : (placement.X, placement.Y, placement.Width, placement.Height);
    }

    internal PdfImagePlacementImportDisposition Disposition { get; }

    internal double Opacity { get; }

    internal OfficeBlendMode BlendMode { get; }

    internal bool CanImport => Disposition == PdfImagePlacementImportDisposition.Import;

    internal bool IsSuppressed =>
        Disposition is PdfImagePlacementImportDisposition.SuppressInvisible or
            PdfImagePlacementImportDisposition.SuppressOutsideVisibleArea or
            PdfImagePlacementImportDisposition.SuppressUnplaced;

    internal bool HasNonDefaultOpacity => Opacity < 1D;

    internal int MappedTransparencyPercent {
        get {
            int percentage = (int)Math.Round((1D - Opacity) * 100D, MidpointRounding.AwayFromZero);
            if (percentage < 0) return 0;
            return percentage > 100 ? 100 : percentage;
        }
    }

    internal bool MappedOpacityIsOmitted => Opacity > 0D && MappedTransparencyPercent >= 100;

    internal bool HasNonNormalBlendMode => BlendMode != OfficeBlendMode.Normal;
}

/// <summary>
/// The visible part of an image placement whose rectangular clip cuts into the image. Bounds are in page user space
/// with a bottom-left origin, like <see cref="PdfImagePlacement"/>; source fractions are measured on the stored image.
/// </summary>
internal sealed class PdfImagePlacementCrop {
    internal PdfImagePlacementCrop(
        double x,
        double y,
        double width,
        double height,
        double sourceLeft,
        double sourceTop,
        double sourceRight,
        double sourceBottom) {
        X = x;
        Y = y;
        Width = width;
        Height = height;
        SourceLeft = sourceLeft;
        SourceTop = sourceTop;
        SourceRight = sourceRight;
        SourceBottom = sourceBottom;
    }

    internal double X { get; }

    internal double Y { get; }

    internal double Width { get; }

    internal double Height { get; }

    internal double SourceLeft { get; }

    internal double SourceTop { get; }

    internal double SourceRight { get; }

    internal double SourceBottom { get; }
}

/// <summary>
/// Keeps reverse-conversion adapters from embedding raw pixels that the source PDF
/// made invisible through placement clipping or an unsupported graphics state.
/// </summary>
internal static partial class PdfImagePlacementImportPolicy {
    private const double GeometryTolerance = 0.001D;

    internal static bool HasVisiblePlacement(PdfLogicalPage page, PdfLogicalImage image) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(image, nameof(image));

        for (int placementIndex = 0; placementIndex < image.Placements.Count; placementIndex++) {
            if (!Analyze(page, image, image.Placements[placementIndex]).IsSuppressed) return true;
        }
        return false;
    }

    internal static PdfImagePlacementImportAssessment Analyze(
        PdfLogicalPage page,
        PdfLogicalImage image,
        PdfImagePlacement? placement,
        PdfImageRotationSupport rotation = PdfImageRotationSupport.None) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(image, nameof(image));

        if (placement == null) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.SuppressUnplaced,
                1D,
                OfficeBlendMode.Normal);
        }

        double opacity = NormalizeOpacity(placement.EffectiveOpacity);
        OfficeBlendMode blendMode = placement.EffectiveBlendMode;
        if (opacity <= 0D) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.SuppressInvisible,
                opacity,
                blendMode);
        }
        if (!HasVisibleIntersection(page, placement)) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.SuppressOutsideVisibleArea,
                opacity,
                blendMode);
        }
        if (image.SourceImage.HasUnresolvedTransparencyMask) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.OmitUnresolvedTransparencyMask,
                opacity,
                blendMode);
        }
        if (image.SourceImage.HasUnsafePassThroughDecode &&
            IsPassThroughScanMimeType(image.SourceImage.ContentType)) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.OmitUnappliedDecode,
                opacity,
                blendMode);
        }
        if (placement.HasSoftMask) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.OmitSoftMask,
                opacity,
                blendMode);
        }
        if (placement.HasUnsupportedBlendMode) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.OmitUnsupportedBlendMode,
                opacity,
                blendMode);
        }
        if (placement.HasUnsupportedImagePaintEffect) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.OmitUnsupportedPaintEffect,
                opacity,
                blendMode);
        }
        if (!placement.IsAxisAligned && !CanPlaceTurned(page, placement, rotation) || !IsFinite(placement.B) || !IsFinite(placement.C)) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.OmitUnsupportedTransform,
                opacity,
                blendMode);
        }
        if (!TryResolveVisibleRectangle(page, image, placement, out PdfImagePlacementCrop? crop)) {
            return new PdfImagePlacementImportAssessment(
                PdfImagePlacementImportDisposition.OmitClippedPixels,
                opacity,
                blendMode);
        }

        return new PdfImagePlacementImportAssessment(
            PdfImagePlacementImportDisposition.Import,
            opacity,
            blendMode,
            crop);
    }

    /// <summary>
    /// Bounds of the visible part of a placement in page user space, from its matrix and clip alone. Reading order uses
    /// this, so it never reads, decodes or validates the image payload.
    /// </summary>
    internal static (double X, double Y, double Width, double Height) GetVisibleGeometry(
        PdfLogicalPage page,
        PdfLogicalImage image,
        PdfImagePlacement placement) {
        Guard.NotNull(page, nameof(page));
        Guard.NotNull(image, nameof(image));
        Guard.NotNull(placement, nameof(placement));
        if (placement.IsAxisAligned && IsFinite(placement.B) && IsFinite(placement.C) &&
            TryResolveVisibleRectangle(page, image, placement, out PdfImagePlacementCrop? crop) && crop != null) {
            return (crop.X, crop.Y, crop.Width, crop.Height);
        }

        return (placement.X, placement.Y, placement.Width, placement.Height);
    }

    /// <summary>
    /// Returns the image file an adapter embeds for an importable placement. Without a crop this is the extracted
    /// payload, with any JPEG EXIF orientation neutralized because the placement matrix alone positions PDF image
    /// samples. With a crop the pixels are decoded, cut to the clip and written as PNG, so the output never carries
    /// pixels the PDF hides. False means the payload could not be prepared and the image must be omitted.
    /// Without <paramref name="copy"/> the bytes can be shared with the image and must only be read.
    /// </summary>
    internal static bool TryGetVisibleImagePayload(
        PdfLogicalImage image,
        PdfImagePlacementImportAssessment assessment,
        out byte[] bytes,
        out string mimeType,
        out string fileExtension,
        bool copy = true) {
        Guard.NotNull(image, nameof(image));
        PdfExtractedImage source = image.SourceImage;
        PdfImagePlacementCrop? crop = assessment.Crop;
        if (crop == null) {
            mimeType = source.ContentType ?? string.Empty;
            fileExtension = source.FileExtension ?? string.Empty;
            try {
                bytes = source.GetDrawingBytes(CancellationToken.None);
                if (copy) bytes = (byte[])bytes.Clone();
            } catch (NotSupportedException) {
                bytes = Array.Empty<byte>();
            }
            return bytes.Length > 0;
        }

        bytes = Array.Empty<byte>();
        mimeType = "image/png";
        fileExtension = ".png";
        return DecodeForCrop(image, CancellationToken.None) is OfficeRasterImage raster && TryCrop(raster, crop, out bytes, out _, out _);
    }

    /// <summary>Decodes an image for <see cref="TryCrop"/>, or returns null when it cannot be decoded within the raster limits.</summary>
    internal static OfficeRasterImage? DecodeForCrop(PdfLogicalImage image, CancellationToken cancellationToken) {
        if (!image.SourceImage.IsImageFile) return null;
        // The placement matrix positions PDF image samples; EXIF orientation would move pixels the crop fractions select.
        return OfficeRasterImageDecoder.TryDecode(image.SourceImage.EncodedBytes, out OfficeRasterImage? raster,
            new OfficeRasterDecodeOptions { ApplyExifOrientation = false }, cancellationToken) ? raster : null;
    }

    /// <summary>Cuts the visible part out of a decoded image and writes it as PNG.</summary>
    internal static bool TryCrop(OfficeRasterImage raster, PdfImagePlacementCrop crop, out byte[] bytes, out int width, out int height) {
        bytes = Array.Empty<byte>();
        int left = ToPixels(crop.SourceLeft, raster.Width);
        int top = ToPixels(crop.SourceTop, raster.Height);
        width = raster.Width - left - ToPixels(crop.SourceRight, raster.Width);
        height = raster.Height - top - ToPixels(crop.SourceBottom, raster.Height);
        if (width <= 0 || height <= 0) return false;

        bytes = OfficePngWriter.Encode(OfficeRasterTransforms.Crop(raster, left, top, width, height));
        return bytes.Length > 0;
    }

    /// <summary>
    /// Uses the source alternative text or the detected figure caption. Internal resource names describe nothing to
    /// a reader, so an image without either gets an empty description rather than a synthetic one.
    /// </summary>
    internal static string GetAlternativeText(PdfLogicalImage image, PdfImagePlacement? placement) {
        Guard.NotNull(image, nameof(image));
        PdfUnderstandingImageRegion? region = null;
        for (int index = 0; index < image.Regions.Count; index++) {
            if (placement == null || ReferenceEquals(image.Regions[index].Placement, placement)) {
                region = image.Regions[index];
                break;
            }
        }
        region ??= image.PrimaryRegion;
        if (!string.IsNullOrWhiteSpace(region?.AltText)) return region!.AltText!.Trim();
        string? caption = region?.Caption?.Region.Text;
        return string.IsNullOrWhiteSpace(caption) ? string.Empty : caption!.Trim();
    }

    /// <summary>Pixel size of the payload <see cref="TryGetVisibleImagePayload"/> embeds for an image of the given size.</summary>
    internal static (int Width, int Height) GetVisiblePixelSize(int width, int height, PdfImagePlacementImportAssessment assessment) {
        if (assessment.Crop is not { } crop) return (width, height);
        return (
            Math.Max(1, width - ToPixels(crop.SourceLeft, width) - ToPixels(crop.SourceRight, width)),
            Math.Max(1, height - ToPixels(crop.SourceTop, height) - ToPixels(crop.SourceBottom, height)));
    }

    /// <summary>
    /// Source pixels the visible payload trims from each edge of an image of the given size, all zero when the whole
    /// image is visible. Placements with the same trims export the same pixels.
    /// </summary>
    internal static (int Left, int Top, int Right, int Bottom) GetVisibleCropPixels(int width, int height, PdfImagePlacementImportAssessment assessment) {
        if (assessment.Crop is not { } crop) return (0, 0, 0, 0);
        return (
            ToPixels(crop.SourceLeft, width),
            ToPixels(crop.SourceTop, height),
            ToPixels(crop.SourceRight, width),
            ToPixels(crop.SourceBottom, height));
    }

    private static int ToPixels(double fraction, int pixels) =>
        Math.Max(0, Math.Min(pixels, (int)Math.Round(fraction * pixels, MidpointRounding.AwayFromZero)));

    private static bool IsPassThroughScanMimeType(string? mimeType) =>
        string.Equals(mimeType, "image/jpeg", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(mimeType, "image/jp2", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(mimeType, "image/j2c", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Resolves the part of a placement that the page shows. A rectangular clip that contains the
    /// image, or trims it by less than half a source pixel (office suites commonly clip every image to its own
    /// rounded frame), leaves the image whole. A rectangular clip that cuts deeper becomes a crop, and so does the
    /// edge of the page. Clips that are not exact rectangles, text clips, and images that the page or a clip cuts at
    /// an angle are refused.
    /// </summary>
    private static bool TryResolveVisibleRectangle(
        PdfLogicalPage page,
        PdfLogicalImage image,
        PdfImagePlacement placement,
        out PdfImagePlacementCrop? crop) {
        crop = null;
        if (placement.Width <= 0D || placement.Height <= 0D) return false;

        double left = placement.X;
        double bottom = placement.Y;
        double right = placement.X + placement.Width;
        double top = placement.Y + placement.Height;

        (double pageWidth, double pageHeight) = page.GetVisualPageSize();
        PdfPagePoint corner = page.MapVisualPointToUserSpace(0D, 0D), opposite = page.MapVisualPointToUserSpace(pageWidth, pageHeight);
        double windowLeft = Math.Min(corner.X, opposite.X), windowRight = Math.Max(corner.X, opposite.X);
        double windowBottom = Math.Min(corner.Y, opposite.Y), windowTop = Math.Max(corner.Y, opposite.Y);

        PdfImageClipInfo? clip = placement.Clip;
        if (clip != null) {
            if (!clip.IsExact ||
                !clip.IsRectangle ||
                clip.ContainsTextClipping ||
                !IsFinite(clip.X) || !IsFinite(clip.Y) ||
                !IsFinite(clip.Width) || !IsFinite(clip.Height) ||
                clip.Width <= 0D ||
                clip.Height <= 0D) return false;

            windowLeft = Math.Max(windowLeft, clip.X);
            windowRight = Math.Min(windowRight, clip.X + clip.Width);
            windowBottom = Math.Max(windowBottom, page.Height - (clip.Y + clip.Height));
            windowTop = Math.Min(windowTop, page.Height - clip.Y);
        }

        if (left < windowLeft || right > windowRight || bottom < windowBottom || top > windowTop) {
            // A trim smaller than half a source pixel does not remove a visible pixel.
            bool quarterTurn = IsQuarterTurn(placement), turned = !quarterTurn && !placement.IsAxisAligned;
            int columns = quarterTurn ? image.Height : image.Width;
            int rows = quarterTurn ? image.Width : image.Height;
            double pixelWidth = columns > 0 ? placement.Width / columns : 0D;
            double pixelHeight = rows > 0 ? placement.Height / rows : 0D;
            // At any other angle, a side of the page crosses the pixels both ways.
            if (turned) pixelWidth = pixelHeight = image.Width > 0 && image.Height > 0 ? Math.Min(Length(placement.A, placement.B) / image.Width, Length(placement.C, placement.D) / image.Height) : 0D;
            double toleranceX = Math.Max(GeometryTolerance, pixelWidth / 2D);
            double toleranceY = Math.Max(GeometryTolerance, pixelHeight / 2D);
            double trimLeft = Trim(windowLeft - left, toleranceX);
            double trimRight = Trim(right - windowRight, toleranceX);
            double trimBottom = Trim(windowBottom - bottom, toleranceY);
            double trimTop = Trim(top - windowTop, toleranceY);

            if (trimLeft > 0D || trimRight > 0D || trimBottom > 0D || trimTop > 0D) {
                // Only a rectangle parallel to the sides of the image is a crop.
                if (turned) return false;
                if (trimLeft + trimRight >= placement.Width - toleranceX ||
                    trimBottom + trimTop >= placement.Height - toleranceY) return false;

                left += trimLeft;
                right -= trimRight;
                bottom += trimBottom;
                top -= trimTop;

                // Fractions follow the stored pixel order. Image row 0 is at the top of the unit square, and a
                // negative scale mirrors the image, so a trimmed user-space edge maps to the opposite source edge.
                double fractionLeft = trimLeft / placement.Width;
                double fractionRight = trimRight / placement.Width;
                double fractionTop = trimTop / placement.Height;
                double fractionBottom = trimBottom / placement.Height;
                // The columns of an image on its side run up or down the page, and its rows across it.
                crop = quarterTurn ? new PdfImagePlacementCrop(
                    left,
                    bottom,
                    right - left,
                    top - bottom,
                    placement.B < 0D ? fractionTop : fractionBottom,
                    placement.C < 0D ? fractionLeft : fractionRight,
                    placement.B < 0D ? fractionBottom : fractionTop,
                    placement.C < 0D ? fractionRight : fractionLeft) : new PdfImagePlacementCrop(
                    left,
                    bottom,
                    right - left,
                    top - bottom,
                    placement.A < 0D ? fractionRight : fractionLeft,
                    placement.D < 0D ? fractionBottom : fractionTop,
                    placement.A < 0D ? fractionLeft : fractionRight,
                    placement.D < 0D ? fractionTop : fractionBottom);

                // A clip that leaves less than one whole source pixel has nothing safe to show. The unrounded size is
                // checked first, because rounding both trimmed edges can still leave one pixel. The small margin keeps
                // an exactly one-pixel crop that floating-point arithmetic lands just below 1.
                const double WholePixel = 1D - 1e-9D;
                if ((columns > 0 && (1D - fractionLeft - fractionRight) * columns < WholePixel) ||
                    (rows > 0 && (1D - fractionTop - fractionBottom) * rows < WholePixel) ||
                    (image.Width > 0 && image.Width - ToPixels(crop.SourceLeft, image.Width) - ToPixels(crop.SourceRight, image.Width) < 1) ||
                    (image.Height > 0 && image.Height - ToPixels(crop.SourceTop, image.Height) - ToPixels(crop.SourceBottom, image.Height) < 1)) {
                    crop = null;
                    return false;
                }
            }
        }

        return true;
    }

    private static double Trim(double value, double tolerance) => value > tolerance ? value : 0D;

    private static bool HasVisibleIntersection(PdfLogicalPage page, PdfImagePlacement placement) {
        if (!IsFinite(placement.X) || !IsFinite(placement.Y) ||
            !IsFinite(placement.Width) || !IsFinite(placement.Height) ||
            placement.Width <= 0D || placement.Height <= 0D ||
            !IsFinite(placement.X + placement.Width) || !IsFinite(placement.Y + placement.Height)) return false;

        PdfSelectionQuad visual = page.MapUserSpaceRectangleToVisual(
            placement.X,
            placement.Y,
            placement.X + placement.Width,
            placement.Y + placement.Height);
        (double pageWidth, double pageHeight) = page.GetVisualPageSize();
        double left = Math.Max(0D, visual.Left);
        double top = Math.Max(0D, visual.Top);
        double right = Math.Min(pageWidth, visual.Right);
        double bottom = Math.Min(pageHeight, visual.Bottom);
        if (right <= left + GeometryTolerance || bottom <= top + GeometryTolerance) return false;

        PdfImageClipInfo? clip = placement.Clip;
        if (clip == null) return true;
        if (!IsFinite(clip.X) || !IsFinite(clip.Y) ||
            !IsFinite(clip.Width) || !IsFinite(clip.Height) ||
            clip.Width <= 0D || clip.Height <= 0D ||
            !IsFinite(clip.X + clip.Width) || !IsFinite(clip.Y + clip.Height)) return false;

        PdfSelectionQuad visualClip = page.MapUserSpaceRectangleToVisual(
            clip.X,
            page.Height - (clip.Y + clip.Height),
            clip.X + clip.Width,
            page.Height - clip.Y);
        left = Math.Max(left, visualClip.Left);
        top = Math.Max(top, visualClip.Top);
        right = Math.Min(right, visualClip.Right);
        bottom = Math.Min(bottom, visualClip.Bottom);
        return right > left + GeometryTolerance && bottom > top + GeometryTolerance;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static double NormalizeOpacity(double opacity) {
        if (double.IsNaN(opacity) || double.IsNegativeInfinity(opacity)) return 0D;
        if (double.IsPositiveInfinity(opacity)) return 1D;
        return Math.Max(0D, Math.Min(1D, opacity));
    }
}
