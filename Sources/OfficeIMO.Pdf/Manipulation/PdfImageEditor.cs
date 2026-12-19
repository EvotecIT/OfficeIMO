using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Canonical placement discovery and mutation owner for images on existing PDF pages.</summary>
internal static partial class PdfImageEditor {
    private const double CoordinateTolerance = 0.01D;
    private const double TransformTolerance = 0.0001D;

    internal static IReadOnlyList<PdfImagePlacement> Placements(byte[] pdf, PdfLoadOptions? readOptions) {
        Guard.NotNull(pdf, nameof(pdf));
        PdfReadDocument document = PdfReadDocument.Open(pdf, readOptions);
        return BindSourceIdentity(
            PdfImageExtractor.ExtractImagePlacements(document)
                .Select(placement => NormalizePlacement(document, placement))
                .ToArray(),
            pdf);
    }

    internal static IReadOnlyList<PdfImagePlacement> Placements(
        PdfReadDocument document,
        byte[] pdf,
        int pageNumber,
        int maximumPlacements = int.MaxValue, string placementLimitName = "ImagePlacements") {
        Guard.NotNull(document, nameof(document));
        Guard.NotNull(pdf, nameof(pdf));
        ValidatePage(pageNumber, document.Pages.Count, nameof(pageNumber));
        document.DemandContentExtraction("image placement");
        PdfReadPage page = document.Pages[pageNumber - 1];
        (double originX, double originY) = page.GetPageBoundaryOrigin();
        return BindSourceIdentity(
            page.GetImagePlacements(pageNumber, maximumPlacements, placementLimitName, static _ => { }, static () => { })
                .Select(placement => NormalizePlacement(placement, originX, originY))
                .ToArray(),
            pdf);
    }

    internal static IReadOnlyList<PdfImagePlacement> Find(byte[] pdf, PdfPageRegion region, PdfLoadOptions? readOptions) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(region, nameof(region));
        PdfReadDocument document = PdfReadDocument.Open(pdf, readOptions);
        ValidatePage(region.PageNumber, document.Pages.Count, nameof(region));
        document.DemandContentExtraction("image placement");
        PdfReadPage page = document.Pages[region.PageNumber - 1];
        (double originX, double originY) = page.GetPageBoundaryOrigin();
        var sourceRegion = new PdfPageRegion(region.PageNumber, region.X + originX, region.Y + originY, region.Width, region.Height);
        return BindSourceIdentity(page
            .GetImagePlacements(region.PageNumber)
            .Where(placement => Intersects(sourceRegion, placement))
            .Select(placement => NormalizePlacement(placement, originX, originY))
            .ToArray(), pdf);
    }

    internal static ImageMutationResult Add(byte[] pdf, PdfPageRegion target, byte[] imageBytes, PdfImageEditOptions? options, PdfLoadOptions? readOptions) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(target, nameof(target));
        Guard.NotNull(imageBytes, nameof(imageBytes));
        PdfReadDocument document = PdfReadDocument.Open(pdf, readOptions);
        ValidatePage(target.PageNumber, document.Pages.Count, nameof(target));
        PdfReadPage page = document.Pages[target.PageNumber - 1];
        (double originX, double originY) = page.GetPageBoundaryOrigin();
        PdfImageEditOptions snapshot = (options ?? new PdfImageEditOptions()).Snapshot();
        // The image fills the region upright on the displayed page: anchor it at the region corner shown lower-left.
        double left = target.X + originX, bottom = target.Y + originY, right = left + target.Width, top = bottom + target.Height;
        int rotation = (int)(Math.Round(page.RotationDegrees / 90D) % 4D) * 90;
        (double x, double y, double width, double height) = rotation switch {
            90 => (right, bottom, target.Height, target.Width),
            180 => (right, top, target.Width, target.Height),
            270 => (left, top, target.Height, target.Width),
            _ => (left, bottom, target.Width, target.Height)
        };
        byte[] output = PdfStamper.StampImage(pdf, imageBytes, CreateStampOptions(target.PageNumber, x, y, width, height, rotation, snapshot, page.GetGeometry().UserUnit ?? 1D), readOptions);
        return new ImageMutationResult(output, 1);
    }

    internal static ImageMutationResult Remove(byte[] pdf, PdfImagePlacement placement, PdfLoadOptions? readOptions) {
        Guard.NotNull(pdf, nameof(pdf));
        PdfImagePlacement current = ResolveUniquePlacement(pdf, placement, readOptions, out _);
        EnsureRemovablePlacement(current);
        EnsureSafeDestructiveContext(pdf, current, requirePortableSourceSemantics: false, readOptions);
        byte[] output = PdfRedactionApplier.RemoveImagePlacements(pdf, new[] { current }, readOptions);
        EnsurePlacementRemoved(output, current, PdfLoadOptions.WithMinimumInputBytes(readOptions, output.LongLength));
        return new ImageMutationResult(output, 1);
    }

    internal static ImageMutationResult Replace(byte[] pdf, PdfImagePlacement placement, byte[] imageBytes, PdfImageEditOptions? options, PdfLoadOptions? readOptions) {
        Guard.NotNull(pdf, nameof(pdf));
        Guard.NotNull(imageBytes, nameof(imageBytes));
        PdfImagePlacement current = ResolveUniquePlacement(pdf, placement, readOptions, out var document);
        EnsureRemovablePlacement(current);
        EnsureSafeDestructiveContext(pdf, current, requirePortableSourceSemantics: true, readOptions);
        EnsureReplaceableSourceImage(pdf, current, readOptions);
        ImageTransform transform = ResolvePortableTransform(current);
        PdfImageEditOptions snapshot = (options ?? new PdfImageEditOptions()).Snapshot();
        byte[] removed = PdfRedactionApplier.RemoveImagePlacements(pdf, new[] { current }, readOptions);
        PdfLoadOptions afterRemovalOptions = PdfLoadOptions.WithMinimumInputBytes(readOptions, removed.LongLength);
        EnsurePlacementRemoved(removed, current, afterRemovalOptions);
        byte[] output = PdfStamper.StampImage(
            removed,
            imageBytes,
            CreateStampOptions(current.PageNumber, current.E, current.F, transform.Width, transform.Height, transform.RotationDegrees, snapshot, document.Pages[current.PageNumber - 1].GetGeometry().UserUnit ?? 1D),
            afterRemovalOptions);
        return new ImageMutationResult(output, 1);
    }

    internal static ImageMutationResult Move(byte[] pdf, PdfImagePlacement placement, double deltaX, double deltaY, PdfImageEditOptions? options, PdfLoadOptions? readOptions) =>
        Transform(pdf, placement, deltaX, deltaY, 1D, options, readOptions);

    internal static ImageMutationResult Transform(byte[] pdf, PdfImagePlacement placement, double deltaX, double deltaY, double scale, PdfImageEditOptions? options, PdfLoadOptions? readOptions) {
        ValidateFinite(deltaX, nameof(deltaX));
        ValidateFinite(deltaY, nameof(deltaY));
        ValidateFinite(scale, nameof(scale));
        if (scale <= 0D) throw new ArgumentOutOfRangeException(nameof(scale), "Image scale must be greater than zero.");
        Guard.NotNull(pdf, nameof(pdf));
        PdfImagePlacement current = ResolveUniquePlacement(pdf, placement, readOptions, out var document);
        EnsureRemovablePlacement(current);
        EnsureSafeDestructiveContext(pdf, current, requirePortableSourceSemantics: true, readOptions);
        ImageTransform transform = ResolvePortableTransform(current);
        PdfExtractedImage image = ResolveMovableImage(pdf, current, readOptions);
        PdfImageEditOptions snapshot = (options ?? new PdfImageEditOptions()).Snapshot();
        byte[] removed = PdfRedactionApplier.RemoveImagePlacements(pdf, new[] { current }, readOptions);
        PdfLoadOptions afterRemovalOptions = PdfLoadOptions.WithMinimumInputBytes(readOptions, removed.LongLength);
        EnsurePlacementRemoved(removed, current, afterRemovalOptions);
        byte[] output = PdfStamper.StampImage(
            removed,
            image.Bytes,
            CreateStampOptions(current.PageNumber,
                current.E + deltaX + (current.A + current.C) * (1D - scale) / 2D,
                current.F + deltaY + (current.B + current.D) * (1D - scale) / 2D,
                transform.Width * scale, transform.Height * scale, transform.RotationDegrees, snapshot, document.Pages[current.PageNumber - 1].GetGeometry().UserUnit ?? 1D),
            afterRemovalOptions);
        return new ImageMutationResult(output, 1);
    }

    private static PdfImagePlacement ResolveUniquePlacement(byte[] pdf, PdfImagePlacement placement, PdfLoadOptions? readOptions, out PdfReadDocument document) {
        Guard.NotNull(placement, nameof(placement));
        string sourceIdentity = ComputeSourceIdentity(pdf);
        if (!string.Equals(placement.SourceDocumentIdentity, sourceIdentity, StringComparison.Ordinal)) {
            throw new InvalidOperationException("The selected image placement does not originate from the current PDF document.");
        }
        PdfReadDocument parsed = PdfReadDocument.Open(pdf, readOptions);
        document = parsed;
        PdfImagePlacement[] matches = PdfImageExtractor.ExtractImagePlacements(parsed)
            .Where(candidate => SamePlacementIdentity(NormalizePlacement(parsed, candidate), placement))
            .ToArray();
        if (matches.Length == 0) {
            throw new InvalidOperationException("The selected image placement does not exist in the current PDF document.");
        }
        if (matches.Length > 1) {
            throw new InvalidOperationException("The selected image placement is ambiguous because multiple invocations have the same resource, transform, and bounds. Select a uniquely placed image before editing.");
        }
        return matches[0];
    }

    private static PdfExtractedImage ResolveMovableImage(byte[] pdf, PdfImagePlacement placement, PdfLoadOptions? readOptions) {
        PdfReadDocument document = PdfReadDocument.Open(pdf, readOptions);
        PdfReadPage page = document.Pages[placement.PageNumber - 1];
        if (page.HasEffectiveOutputIntentColorTransform) {
            throw new NotSupportedException("Moving an image from an output-managed page is not supported because restamping would apply the catalog output profile a second time.");
        }

        PdfImagePlacement[] currentPlacements = page
            .GetImagePlacements(placement.PageNumber)
            .Where(candidate => SamePlacementIdentity(candidate, placement))
            .ToArray();
        if (currentPlacements.Length != 1) {
            throw new NotSupportedException("The selected image placement could not be resolved uniquely for a safe move.");
        }
        PdfImagePlacement current = currentPlacements[0];
        IReadOnlyList<PdfExtractedImage> images = page
            .GetImages(placement.PageNumber, new[] { current });
        PdfExtractedImage[] matches = images.Where(image =>
            image.PageNumber == current.PageNumber &&
            string.Equals(image.ResourceName, current.ResourceName, StringComparison.Ordinal) &&
            image.ObjectNumber == current.ObjectNumber &&
            (image.ObjectNumber > 0 || image.DirectStreamIdentity == current.DirectStreamIdentity)).ToArray();
        if (matches.Length != 1) {
            throw new NotSupportedException("The selected image payload could not be resolved uniquely for a safe move.");
        }

        PdfExtractedImage image = matches[0];
        if (!image.IsImageFile) {
            throw new NotSupportedException("Moving this image is not supported because its decoded payload is not a complete portable image file.");
        }
        if (image.IsImageMask) {
            throw new NotSupportedException("Moving an ImageMask placement is not supported because its paint color is owned by page graphics state.");
        }
        if (image.HasUnresolvedTransparencyMask) {
            throw new NotSupportedException("Moving this image is not supported because its PDF transparency mask could not be represented in the extracted image payload.");
        }
        if (image.Interpolate) {
            throw new NotSupportedException("Moving this image is not supported because its interpolation setting cannot be preserved during restamping.");
        }
        // The extracted payload type identifies pass-through JPEG/JPX even when the source
        // uses a prefix filter chain; Filter is only a lossy display string.
        bool isJpeg = string.Equals(image.ContentType, "image/jpeg", StringComparison.Ordinal);
        bool isJpeg2000 = string.Equals(image.ContentType, "image/jp2", StringComparison.Ordinal) ||
            string.Equals(image.ContentType, "image/j2c", StringComparison.Ordinal);
        if ((isJpeg || isJpeg2000) && image.HasUnsafePassThroughDecode) {
            throw new NotSupportedException("Moving this encoded image is not supported because its PDF Decode semantics would be lost during restamping.");
        }
        if (isJpeg) {
            if (image.HasDecodeParameters) {
                throw new NotSupportedException("Moving this JPEG image is not supported because its PDF DecodeParms semantics would be lost during restamping.");
            }
            if (image.BitsPerComponent != 8 ||
                (!string.Equals(image.ColorSpace, "DeviceGray", StringComparison.Ordinal) &&
                 !string.Equals(image.ColorSpace, "DeviceRGB", StringComparison.Ordinal) &&
                 !string.Equals(image.ColorSpace, "DeviceCMYK", StringComparison.Ordinal))) {
                throw new NotSupportedException("Moving this JPEG image is not supported because its PDF color-space or component semantics are not portable to image stamping.");
            }
        }
        return image;
    }

    private static ImageTransform ResolvePortableTransform(PdfImagePlacement placement) {
        if (placement.ClipPath != null) {
            throw new NotSupportedException("Replacing or moving a clipped image placement is not supported because the clip path cannot be preserved by image stamping.");
        }
        if (placement.AuthoredOpacity.HasValue && Math.Abs(placement.AuthoredOpacity.Value - 1D) > TransformTolerance) {
            throw new NotSupportedException("Replacing or moving an image placement with graphics-state opacity is not supported because the opacity cannot be preserved by image stamping.");
        }
        if (placement.AuthoredBlendMode.HasValue && placement.AuthoredBlendMode.Value != OfficeBlendMode.Normal) {
            throw new NotSupportedException("Replacing or moving an image placement with a non-normal blend mode is not supported because the blend state cannot be preserved by image stamping.");
        }
        if (placement.HasUnsupportedBlendMode) {
            throw new NotSupportedException("Replacing or moving an image placement with an unsupported blend mode is not supported because that blend state cannot be preserved by image stamping.");
        }
        if (placement.HasUnsupportedImagePaintEffect) {
            throw new NotSupportedException("Replacing or moving an image placement with an unsupported graphics-state paint effect is not supported because that paint state cannot be preserved by image stamping.");
        }
        if (placement.HasSoftMask) {
            throw new NotSupportedException("Replacing or moving an image placement with a graphics-state soft mask is not supported because the mask cannot be preserved by image stamping.");
        }

        double width = Math.Sqrt((placement.A * placement.A) + (placement.B * placement.B));
        double height = Math.Sqrt((placement.C * placement.C) + (placement.D * placement.D));
        double determinant = (placement.A * placement.D) - (placement.B * placement.C);
        double dot = (placement.A * placement.C) + (placement.B * placement.D);
        double scale = Math.Max(1D, width * height);
        if (width <= TransformTolerance || height <= TransformTolerance || determinant <= TransformTolerance || Math.Abs(dot) > TransformTolerance * scale) {
            throw new NotSupportedException("Replacing or moving a skewed, reflected, or degenerate image placement is not supported because its transform cannot be reproduced by image stamping.");
        }

        double rotationDegrees = Math.Atan2(placement.B, placement.A) * (180D / Math.PI);
        return new ImageTransform(width, height, rotationDegrees);
    }

    private static void EnsureRemovablePlacement(PdfImagePlacement placement) {
        if (placement.InlineImageStream != null) {
            throw new NotSupportedException("Editing an inline-image placement is not supported because its binary content-stream framing cannot yet be rewritten independently. XObject image placements remain fully supported.");
        }
        if (placement.Width <= CoordinateTolerance || placement.Height <= CoordinateTolerance) {
            throw new NotSupportedException("Editing a degenerate image placement with zero visible area is not supported.");
        }
    }

    private static void EnsurePlacementRemoved(byte[] pdf, PdfImagePlacement placement, PdfLoadOptions? readOptions) {
        if (PdfImageExtractor.ExtractImagePlacements(PdfReadDocument.Open(pdf, readOptions))
            .Any(candidate => SamePlacementIdentity(candidate, placement))) {
            throw new InvalidOperationException("The selected image placement could not be removed safely; no successful edit result was produced.");
        }
    }

    private static PdfImageStampOptions CreateStampOptions(int pageNumber, double x, double y, double width, double height, double rotationDegrees, PdfImageEditOptions options, double userUnit) =>
        new PdfImageStampOptions {
            TargetPages = OfficePageSelector.From(pageNumber),
            X = global::OfficeIMO.OfficeLength.Points(x * userUnit),
            Y = global::OfficeIMO.OfficeLength.Points(y * userUnit),
            Width = global::OfficeIMO.OfficeLength.Points(width * userUnit),
            Height = global::OfficeIMO.OfficeLength.Points(height * userUnit),
            Rotation = -rotationDegrees,
            RotationInUserSpace = true,
            MaxEncodedImageBytes = options.MaxEncodedImageBytes,
            BehindContent = options.Layer == PdfImageEditLayer.BehindExistingContent
        };

    internal static bool SamePlacementIdentity(PdfImagePlacement left, PdfImagePlacement right) =>
        left.PageNumber == right.PageNumber &&
        string.Equals(left.ResourceName, right.ResourceName, StringComparison.Ordinal) &&
        left.ObjectNumber == right.ObjectNumber &&
        (left.ObjectNumber != 0 || left.DirectStreamIdentity == right.DirectStreamIdentity) &&
        NearlyEqual(left.A, right.A) && NearlyEqual(left.B, right.B) &&
        NearlyEqual(left.C, right.C) && NearlyEqual(left.D, right.D) &&
        NearlyEqual(left.E, right.E) && NearlyEqual(left.F, right.F) &&
        NearlyEqual(left.X, right.X) && NearlyEqual(left.Y, right.Y) &&
        NearlyEqual(left.Width, right.Width) && NearlyEqual(left.Height, right.Height);

    private static bool Intersects(PdfPageRegion region, PdfImagePlacement placement) =>
        region.PageNumber == placement.PageNumber &&
        region.X < placement.X + placement.Width - CoordinateTolerance &&
        region.Right > placement.X + CoordinateTolerance &&
        region.Y < placement.Y + placement.Height - CoordinateTolerance &&
        region.Top > placement.Y + CoordinateTolerance;

    private static PdfImagePlacement NormalizePlacement(PdfReadDocument document, PdfImagePlacement placement) {
        (double originX, double originY) = document.Pages[placement.PageNumber - 1].GetPageBoundaryOrigin();
        return NormalizePlacement(placement, originX, originY);
    }

    private static PdfImagePlacement NormalizePlacement(PdfImagePlacement placement, double originX, double originY) =>
        new PdfImagePlacement(
            placement.PageNumber,
            placement.ResourceName,
            placement.ObjectNumber,
            placement.DirectStreamIdentity,
            placement.A,
            placement.B,
            placement.C,
            placement.D,
            placement.E - originX,
            placement.F - originY,
            placement.X - originX,
            placement.Y - originY,
            placement.Width,
            placement.Height,
            placement.ClipPath,
            placement.ImageMaskColor,
            placement.AuthoredOpacity,
            placement.InlineImageStream,
            placement.InlineImageResources,
            placement.PaintOrder,
            renderingIntent: placement.RenderingIntent,
            blendMode: placement.AuthoredBlendMode,
            hasUnsupportedBlendMode: placement.HasUnsupportedBlendMode,
            hasUnsupportedPaintState: placement.HasUnsupportedPaintState,
            hasUnsupportedImagePaintEffect: placement.HasUnsupportedImagePaintEffect,
            hasSoftMask: placement.HasSoftMask,
            hasAuthoredRenderingIntent: placement.HasAuthoredRenderingIntent,
            contentOrderKey: placement.ContentOrderKey);

    private static bool NearlyEqual(double left, double right) => Math.Abs(left - right) <= CoordinateTolerance;

    private static void ValidatePage(int pageNumber, int pageCount, string parameterName) {
        if (pageNumber > pageCount) throw new ArgumentOutOfRangeException(parameterName, "Page number is outside the current PDF document.");
    }

    private static void ValidateFinite(double value, string parameterName) {
        if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(parameterName, "Image movement offset must be finite.");
    }

    internal sealed class ImageMutationResult {
        internal ImageMutationResult(byte[] bytes, int affectedCount) {
            Bytes = bytes;
            AffectedCount = affectedCount;
        }

        internal byte[] Bytes { get; }
        internal int AffectedCount { get; }
    }

    private readonly struct ImageTransform {
        internal ImageTransform(double width, double height, double rotationDegrees) {
            Width = width;
            Height = height;
            RotationDegrees = rotationDegrees;
        }

        internal double Width { get; }
        internal double Height { get; }
        internal double RotationDegrees { get; }
    }
}
