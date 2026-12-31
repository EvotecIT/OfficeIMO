namespace OfficeIMO.Drawing;

internal static partial class OfficeDrawingRasterRenderer {
    internal static void RenderImage(
        OfficeRasterCanvas canvas,
        OfficeDrawingImage drawingImage,
        double scale,
        IOfficeRasterImageCodec? imageCodec,
        long maximumRasterPixels,
        System.Threading.CancellationToken cancellationToken,
        string? diagnosticSource = null,
        ICollection<OfficeDiagnostic>? diagnosticSink = null) {
        if (drawingImage.Opacity <= 0D) return;
        OfficeImageProjection projection = drawingImage.Projection.Scale(scale);
        if (!canvas.IntersectsVisibleSurface(projection.CreateUnitSquareTransform(), 1D, 1D,
            includePartialCoverage: drawingImage.Interpolate)) return;
        (double targetWidth, double targetHeight) = GetImageTargetSize(canvas, drawingImage.Projection, scale);
        long consumedPixels = canvas.TransformedTextBudget.IntermediatePixels;
        if (TryDecodeImage(
                drawingImage.EncodedBytes,
                drawingImage.ContentType,
                targetWidth,
                targetHeight,
                imageCodec,
                canvas.TextShapingProvider,
                canvas.TextShapingLanguage,
                diagnosticSink ?? canvas.DiagnosticSink,
                diagnosticSource ?? canvas.DiagnosticSource,
                canvas.TransformedTextBudget,
                canvas.ImageCache,
                maximumRasterPixels,
                drawingImage.Opacity < 1D,
                drawingImage.Interpolate || canvas.PdfImageSampling,
                cancellationToken,
                out OfficeRasterImage? image,
                out bool reduced) &&
            image != null) {
            if (drawingImage.Opacity < 1D) {
                canvas.ChargeIntermediateSurfacePixels((long)image.Width * image.Height, maximumRasterPixels);
                image = ApplyImageOpacity(image, drawingImage.Opacity);
            }

            canvas.DrawImage(image, projection, drawingImage.Interpolate);
            ReleaseImage(canvas.TransformedTextBudget, consumedPixels, reduced);
        }
    }

    /// <summary>Renders a whole image through a drawing-space transform of its unit square, sampling the source once.</summary>
    internal static void RenderAffineImage(
        OfficeRasterCanvas canvas,
        OfficeDrawingImage drawingImage,
        OfficeTransform unitSquare,
        double scale,
        IOfficeRasterImageCodec? imageCodec,
        long maximumRasterPixels,
        System.Threading.CancellationToken cancellationToken) {
        if (drawingImage.Opacity <= 0D) return;
        var scaled = new OfficeTransform(unitSquare.M11 * scale, unitSquare.M12 * scale, unitSquare.M21 * scale,
            unitSquare.M22 * scale, unitSquare.OffsetX * scale, unitSquare.OffsetY * scale);
        if (!canvas.IntersectsVisibleSurface(scaled, 1D, 1D, includePartialCoverage: drawingImage.Interpolate)) return;
        // Decode at the length of each transformed image axis on the output grid.
        double targetWidth = System.Math.Sqrt(System.Math.Pow(scaled.M11 * canvas.CoordinateScaleX, 2D) + System.Math.Pow(scaled.M12 * canvas.CoordinateScaleY, 2D));
        double targetHeight = System.Math.Sqrt(System.Math.Pow(scaled.M21 * canvas.CoordinateScaleX, 2D) + System.Math.Pow(scaled.M22 * canvas.CoordinateScaleY, 2D));
        long consumedPixels = canvas.TransformedTextBudget.IntermediatePixels;
        if (TryDecodeImage(
                drawingImage.EncodedBytes,
                drawingImage.ContentType,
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
                drawingImage.Opacity < 1D,
                drawingImage.Interpolate || canvas.PdfImageSampling,
                cancellationToken,
                out OfficeRasterImage? image,
                out bool reduced) &&
            image != null) {
            if (drawingImage.Opacity < 1D) {
                canvas.ChargeIntermediateSurfacePixels((long)image.Width * image.Height, maximumRasterPixels);
                image = ApplyImageOpacity(image, drawingImage.Opacity);
            }

            canvas.DrawImage(image, scaled, drawingImage.Interpolate);
            ReleaseImage(canvas.TransformedTextBudget, consumedPixels, reduced);
        }
    }

    private static (double Width, double Height) GetImageTargetSize(
        OfficeRasterCanvas canvas, OfficeImageProjection projection, double scale) {
        (double axisX, double axisY) = GetEffectAxisScales(
            projection.CreateFrameTransform().CreateDestinationTransform(),
            canvas.CoordinateScaleX, canvas.CoordinateScaleY);
        return (projection.Width * scale * axisX / projection.SourceWidth,
            projection.Height * scale * axisY / projection.SourceHeight);
    }

    private static bool TryDecodeImage(
        byte[] bytes,
        string? contentType,
        double targetWidth,
        double targetHeight,
        IOfficeRasterImageCodec? imageCodec,
        IOfficeTextShapingProvider? textShapingProvider,
        string? textShapingLanguage,
        ICollection<OfficeDiagnostic>? diagnosticSink,
        string? diagnosticSource,
        OfficeRasterTransformedTextBudget transformedTextBudget,
        OfficeRasterImageCache? imageCache,
        long maximumRasterPixels,
        bool copied,
        bool filtered,
        System.Threading.CancellationToken cancellationToken,
        out OfficeRasterImage? image,
        out bool reduced) {
        // Inspect the selected output before managed decode allocates it. The
        // remaining shared budget may be smaller than the per-image limit.
        long reservedPixels = 0L;
        long remainingPixels = maximumRasterPixels - transformedTextBudget.IntermediatePixels;
        var decodeOptions = new OfficeRasterDecodeOptions {
            ImageCodec = imageCodec is OfficeRasterImageFallbackCodec fallbackCodec ? fallbackCodec.SourceCodec : imageCodec,
            MaxDecodedPixels = Math.Min(maximumRasterPixels, OfficeRasterGuards.MaxPixels),
            MaximumInspectionWorkPixels = Math.Max(1L, Math.Min(remainingPixels, OfficeRasterGuards.MaxPixels)),
            CancellationToken = cancellationToken
        };
        reduced = false;
        // A Windows metafile is drawn at the size it is placed in. One with records that cannot be drawn goes to the
        // codec of the caller first.
        if (OfficeMetafileSvgConverter.IsMetafile(bytes) && bytes.Length <= decodeOptions.MaxEncodedBytes &&
            OfficeMetafileSvgConverter.TryReadDrawing(bytes, out OfficeDrawing? metafile, out string? omitted, cancellationToken)) {
            if (omitted != null && OfficeMetafileSvgConverter.TryDecodeWithCallerCodec(bytes, imageCodec, maximumRasterPixels, cancellationToken, out image)) {
                transformedTextBudget.ChargeIntermediateSurfacePixels((long)image!.Width * image.Height, maximumRasterPixels);
                (imageCodec as OfficeRasterImageFallbackCodec)?.AddCallerCodecDiagnostic(contentType);
                return true;
            }
            long pixelsBefore = transformedTextBudget.IntermediatePixels;
            try {
                image = RenderVectorImage(metafile!, targetWidth, targetHeight, imageCodec, textShapingProvider, textShapingLanguage,
                    diagnosticSink, diagnosticSource, transformedTextBudget, maximumRasterPixels,
                    OfficeMetafileSvgConverter.MaximumClipEdgeChecks, cancellationToken);
                if (omitted != null) ReportOmission(omitted);
                return true;
            } catch (InvalidDataException) {
                // Clip work beyond its limit; the natural-size decode below may still fit. The abandoned surface no longer counts.
                transformedTextBudget.IntermediatePixels = pixelsBefore;
            }
        }
        reduced = TryDecodeReducedImage(bytes, targetWidth, targetHeight, transformedTextBudget, maximumRasterPixels, copied, filtered,
            diagnosticSink, diagnosticSource, cancellationToken, out image);
        if (reduced) return true;
        bool identifiedManagedRaster = OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo identified) &&
            (identified.Format == OfficeImageFormat.Png || identified.Format == OfficeImageFormat.Jpeg ||
             identified.Format == OfficeImageFormat.Bmp || identified.Format == OfficeImageFormat.Webp ||
             identified.Format == OfficeImageFormat.Gif || identified.Format == OfficeImageFormat.Tiff ||
             identified.Format == OfficeImageFormat.Avif || identified.Format == OfficeImageFormat.Heic);
        if (identifiedManagedRaster) {
            if (!OfficeRasterImageDecoder.IsWithinPixelLimit(identified.Width, identified.Height, maximumRasterPixels)) {
                image = null;
                AddImageDecodeOmission(diagnosticSink, diagnosticSource,
                    "The embedded image dimensions exceed the configured raster limit.");
                if (imageCodec is RequiredImageCodec) throw new NotSupportedException(
                    "Raster rendering cannot decode the image within the raster limit.");
                return false;
            }
            // Identification reports the first TIFF page and the output canvas
            // for other managed formats. Reserve before inspection, which may
            // validate GIF frames or decode WebP pixels.
            reservedPixels = (long)identified.Width * identified.Height;
            transformedTextBudget.ChargeIntermediateSurfacePixels(reservedPixels, maximumRasterPixels);
        }
        bool decoded = false;
        image = null;
        // A cached image was decoded by the managed decoder without diagnostics, so a hit has none to report.
        OfficeRasterDecodeInfo? decodeInfo = null;
        if (imageCache != null && imageCache.TryGetDecoded(bytes, out OfficeRasterImage cachedImage)) {
            image = cachedImage;
            decoded = true;
        } else {
            try {
                decoded = OfficeRasterImageDecoder.TryDecode(bytes, decodeOptions, out image, out decodeInfo) && image != null;
            } finally {
                if (!decoded && reservedPixels > 0L) transformedTextBudget.ReleaseIntermediateSurfacePixels(reservedPixels);
            }
            if (decoded && image != null && decodeInfo != null && !decodeInfo.UsedCallerCodec && decodeInfo.OmittedContent == null &&
                !decodeInfo.AnimationDiscarded && !decodeInfo.FramesOrPagesDiscarded && decodeInfo.ColorNote == null)
                imageCache?.AddDecoded(bytes, image);
        }
        if (decoded && image != null) {
            if (decodeInfo != null && decodeInfo.UsedCallerCodec && imageCodec is OfficeRasterImageFallbackCodec successfulFallback)
                successfulFallback.AddCallerCodecDiagnostic(contentType);
            if (decodeInfo != null && (decodeInfo.AnimationDiscarded || decodeInfo.FramesOrPagesDiscarded)) {
                diagnosticSink?.Add(OfficeImageExportDiagnostics.Create(
                    OfficeDiagnosticSeverity.Warning,
                    OfficeImageExportDiagnosticCodes.SourceImageStaticFrameSelected,
                    decodeInfo.Diagnostic ?? "The selected static image does not retain animation or other frames/pages.",
                    diagnosticSource, OfficeConversionLossKind.Omission));
            }
            if (decodeInfo?.OmittedContent != null) ReportOmission(decodeInfo.OmittedContent);
            if (decodeInfo?.ColorNote is string colorNote)
                diagnosticSink?.Add(OfficeImageExportDiagnostics.CreateColorNote(colorNote, diagnosticSource));
            if (reservedPixels == 0L) {
                transformedTextBudget.ChargeIntermediateSurfacePixels((long)image.Width * image.Height, maximumRasterPixels);
            } else if ((long)image.Width * image.Height != reservedPixels) {
                long actualPixels = (long)image.Width * image.Height;
                if (actualPixels > reservedPixels) {
                    transformedTextBudget.ChargeIntermediateSurfacePixels(actualPixels - reservedPixels, maximumRasterPixels);
                } else {
                    transformedTextBudget.ReleaseIntermediateSurfacePixels(reservedPixels - actualPixels);
                }
            }
            return true;
        }
        // Only a decode attempt reaches this point, and it always reports its outcome.
        OfficeRasterDecodeInfo failure = decodeInfo!;
        if (failure.CodecUnavailableReason != OfficeRasterCodecUnavailableReason.None) {
            diagnosticSink?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Error,
                global::OfficeIMO.OfficeDiagnosticCodes.ImageCodecUnavailable,
                failure.CodecUnavailableReason + ": " + failure.Diagnostic, diagnosticSource));
            if (imageCodec is RequiredImageCodec) throw new OfficeRasterDecodeException(failure);
        }
        // A placeholder is a representation of decode failure, not decoded source
        // pixels. Generate it only after validating the managed source container.
        if (identifiedManagedRaster && failure.Container != null && imageCodec is OfficeRasterImageFallbackCodec fallback) {
            int width = Math.Min(32, failure.Container.CanvasWidth);
            int height = Math.Min(32, failure.Container.CanvasHeight);
            transformedTextBudget.ChargeIntermediateSurfacePixels((long)width * height, maximumRasterPixels);
            image = fallback.CreateFallbackImage(contentType, width, height, failure.Diagnostic);
            return true;
        }
        // Managed raster providers, including caller-decoded WebP, run inside
        // the shared inspected boundary. Only the unsupported JPEG frame subset
        // has a separate fallback because managed inspection cannot describe it.
        bool callerCodecInputWithinLimit = bytes.Length <= decodeOptions.MaxEncodedBytes;
        bool callerDecodedJpeg = callerCodecInputWithinLimit && identifiedManagedRaster && identified.Format == OfficeImageFormat.Jpeg &&
            OfficeImageReader.HasCompleteJpegPayload(bytes, cancellationToken,
                requireManagedFrame: false, validateMetadata: true, allowAppendedData: true) &&
            !OfficeImageReader.HasCompleteJpegPayload(bytes, cancellationToken,
                requireManagedFrame: true, validateMetadata: true, allowAppendedData: true);
        if (identifiedManagedRaster && !callerDecodedJpeg ||
            OfficeImageReader.HasWebpSignature(bytes) || OfficeImageReader.HasAvifSignature(bytes, cancellationToken) ||
            OfficeImageReader.MayContainHeic(bytes, cancellationToken) || OfficeImageInfo.FromContentType(contentType) == OfficeImageFormat.Heic ||
            !callerCodecInputWithinLimit) {
            AddImageDecodeOmission(diagnosticSink, diagnosticSource,
                failure.Diagnostic ?? "The embedded image could not be decoded within the configured limits.");
            if (imageCodec is RequiredImageCodec) throw new NotSupportedException(
                "Raster rendering cannot decode the image within the managed raster limits.");
            return false;
        }
        if (IsSvg(bytes, contentType) &&
            OfficeSvgDrawingReader.TryRead(bytes, new OfficeSvgDrawingReaderOptions {
                CancellationToken = cancellationToken
            }, out OfficeDrawing? vector, out int unsupportedFeatureCount) &&
            vector != null &&
            unsupportedFeatureCount == 0) {
            image = RenderVectorImage(vector, targetWidth, targetHeight, imageCodec, textShapingProvider, textShapingLanguage,
                diagnosticSink, diagnosticSource, transformedTextBudget, maximumRasterPixels, 100_000_000L, cancellationToken);
            return true;
        }
        var jpegFallback = callerDecodedJpeg ? imageCodec as OfficeRasterImageFallbackCodec : null;
        var sourceCodec = jpegFallback != null ? jpegFallback.SourceCodec : imageCodec;
        bool callerSucceeded = false;
        try {
            callerSucceeded = sourceCodec != null &&
                sourceCodec.TryDecode((byte[])bytes.Clone(), contentType, out image) && image != null;
        } catch (Exception exception) when (jpegFallback != null &&
            (exception is ArgumentException || exception is FormatException || exception is InvalidOperationException ||
             exception is System.IO.IOException || exception is NotSupportedException || exception is OverflowException)) {
            image = null;
        }
        cancellationToken.ThrowIfCancellationRequested();
        int expectedWidth = identified.Width;
        int expectedHeight = identified.Height;
        if (callerDecodedJpeg && OfficeImageOrientationNormalizer.TryRead(bytes, cancellationToken, out var orientation) &&
            orientation is >= OfficeImageOrientation.Transpose and <= OfficeImageOrientation.Rotate90CounterClockwise) {
            expectedWidth = identified.Height;
            expectedHeight = identified.Width;
        }
        if (callerSucceeded && image != null &&
            !OfficeRasterImageDecoder.IsWithinPixelLimit(image.Width, image.Height, maximumRasterPixels)) {
            AddImageDecodeOmission(diagnosticSink, diagnosticSource,
                "The caller-decoded image dimensions exceed the configured raster limit.");
        }
        if (callerSucceeded && image != null && (!callerDecodedJpeg || (image.Width == expectedWidth && image.Height == expectedHeight)) &&
            OfficeRasterImageDecoder.IsWithinPixelLimit(image.Width, image.Height, maximumRasterPixels)) {
            transformedTextBudget.ChargeIntermediateSurfacePixels((long)image.Width * image.Height, maximumRasterPixels);
            jpegFallback?.AddCallerCodecDiagnostic(contentType);
            return true;
        }
        image = null;
        if (jpegFallback != null) {
            int width = Math.Min(32, identified.Width), height = Math.Min(32, identified.Height);
            transformedTextBudget.ChargeIntermediateSurfacePixels((long)width * height, maximumRasterPixels);
            image = jpegFallback.CreateFallbackImage(contentType, width, height, failure.Diagnostic);
            return true;
        }
        return false;

        void ReportOmission(string content) {
            if (diagnosticSink != null) diagnosticSink.Add(OfficeMetafileSvgConverter.CreateOmissionDiagnostic(content, diagnosticSource));
            else (imageCodec as OfficeRasterImageFallbackCodec)?.AddMetafileOmissionDiagnostic(content);
        }
    }

    /// <summary>Draws a vector image at the size it is placed in.</summary>
    private static OfficeRasterImage RenderVectorImage(
        OfficeDrawing vector,
        double targetWidth,
        double targetHeight,
        IOfficeRasterImageCodec? imageCodec,
        IOfficeTextShapingProvider? textShapingProvider,
        string? textShapingLanguage,
        ICollection<OfficeDiagnostic>? diagnosticSink,
        string? diagnosticSource,
        OfficeRasterTransformedTextBudget transformedTextBudget,
        long maximumRasterPixels,
        long maximumClipEdgeChecks,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        double scaleX = Math.Max(1D, targetWidth) / vector.Width;
        double scaleY = Math.Max(1D, targetHeight) / vector.Height;
        double scale = Math.Max(scaleX, scaleY);
        double vectorPixels = Math.Ceiling(vector.Width * scaleX) * Math.Ceiling(vector.Height * scaleY);
        if (vectorPixels > long.MaxValue) {
            throw OfficeImageRasterLimit.Exceeded(scale, long.MaxValue, maximumRasterPixels,
                OfficeRasterImageEncoder.GetMaximumDimension(OfficeImageExportFormat.Png));
        }
        transformedTextBudget.ChargeIntermediateSurfacePixels((long)vectorPixels, maximumRasterPixels);
        // Plan and charge the actual projected axes. A uniform nested-vector
        // cap can both allocate an unrelated large surface and blur fine codes.
        return RenderCore(vector, new OfficeDrawingRasterRenderOptions {
            Scale = scale,
            Background = OfficeColor.Transparent,
            ImageCodec = imageCodec,
            TextShapingProvider = textShapingProvider,
            TextShapingLanguage = textShapingLanguage,
            DiagnosticSink = diagnosticSink,
            DiagnosticSource = diagnosticSource,
            TransformedTextBudget = transformedTextBudget,
            MaxRasterPixels = maximumRasterPixels,
            MaxClipEdgeChecks = maximumClipEdgeChecks,
            CancellationToken = cancellationToken
        }, scaleX, scaleY);
    }

    /// <summary>
    /// Decodes a PNG or baseline JPEG that no full decode can hold, or that does not fit beside the surfaces already in
    /// use, at the detail the output needs. A scan is usually many
    /// times finer than the picture it lands on, so the reduced image shows the same page. A lower limit set by the caller
    /// is not worked around: such an image is left out and reported.
    /// </summary>
    private static bool TryDecodeReducedImage(byte[] bytes, double targetWidth, double targetHeight,
        OfficeRasterTransformedTextBudget transformedTextBudget, long maximumRasterPixels, bool copied, bool filtered,
        ICollection<OfficeDiagnostic>? diagnosticSink, string? diagnosticSource,
        System.Threading.CancellationToken cancellationToken, out OfficeRasterImage? image) {
        image = null;
        if (!OfficeRasterReducedDecoder.TryIdentify(bytes, out OfficeImageFormat format, out int width, out int height) ||
            maximumRasterPixels < OfficeRasterGuards.MaxPixels && (long)width * height > maximumRasterPixels) return false;
        // Drawing a filtered image below its own size needs a smoothed copy at output size, and opacity needs a copy too.
        // Keep room for both, so an image that does not fit is left out here instead of failing the export later.
        int outputWidth = (int)Math.Min(width, Math.Ceiling(targetWidth) + 1D), outputHeight = (int)Math.Min(height, Math.Ceiling(targetHeight) + 1D);
        bool smoothed = filtered && (Math.Ceiling(targetWidth) < width || Math.Ceiling(targetHeight) < height);
        long available = transformedTextBudget.GetRemainingIntermediateSurfacePixels(maximumRasterPixels) -
            (smoothed ? OfficeRasterResampler.GetStreamingAreaPixelCost(outputWidth, outputHeight) : 0L);
        bool fullDecodeFits = maximumRasterPixels < OfficeRasterGuards.MaxPixels ||
            (long)width * height * (copied ? 2L : 1L) <= available;
        if ((long)width * height <= OfficeRasterGuards.MaxPixels && bytes.Length <= OfficeRasterGuards.MaxEncodedBytes && fullDecodeFits) return false;
        available /= 2L;
        if (available <= 0L) return false;
        int reduction = OfficeRasterReducedDecoder.ChooseReduction(format, width, height, targetWidth, targetHeight,
            Math.Min(OfficeRasterGuards.MaxPixels, available));
        if (reduction == 0 || !transformedTextBudget.TryChargeReducedSource(Math.Max((long)width * height, bytes.Length))) return false;
        if (!OfficeRasterReducedDecoder.TryDecode(bytes, format, reduction, cancellationToken, out image) || image == null) return false;
        if (OfficeRasterImageDecoder.ApplyEmbeddedColorProfile(bytes, format, new OfficeRasterDecodeOptions { CancellationToken = cancellationToken }, ref image) is string colorNote)
            diagnosticSink?.Add(OfficeImageExportDiagnostics.CreateColorNote(colorNote, diagnosticSource));
        transformedTextBudget.ChargeIntermediateSurfacePixels((long)image.Width * image.Height, maximumRasterPixels);
        if (reduction > 1 && (image.Width < targetWidth || image.Height < targetHeight)) {
            diagnosticSink?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                OfficeImageExportDiagnosticCodes.RasterScaleReduced,
                "The embedded image was drawn with less detail than the output to stay within the raster limit.",
                diagnosticSource, OfficeConversionLossKind.Approximation));
        }
        return true;
    }

    /// <summary>
    /// Returns the pixels of an image, which nothing holds once it is drawn, to later content. The source of a reduced
    /// image is already charged; other images count against the pixels that one operation may read.
    /// </summary>
    private static void ReleaseImage(OfficeRasterTransformedTextBudget budget, long consumedPixels, bool reduced, long sourcePixels = 0L) {
        long pixels = budget.IntermediatePixels - consumedPixels;
        if (pixels > 0L && (reduced || budget.TryChargeReleasedImage(Math.Max(pixels, sourcePixels)))) budget.ReleaseIntermediateSurfacePixels(pixels);
    }

    private static void AddImageDecodeOmission(
        ICollection<OfficeDiagnostic>? diagnostics, string? source, string message) =>
        diagnostics?.Add(OfficeImageExportDiagnostics.Create(
            OfficeDiagnosticSeverity.Warning,
            OfficeImageExportDiagnosticCodes.SourceImageDecodeOmitted,
            message, source, OfficeConversionLossKind.Omission));

    private static bool IsSvg(byte[] bytes, string? contentType) =>
        OfficeImageInfo.FromContentType(contentType) == OfficeImageFormat.Svg ||
        (OfficeImageReader.TryIdentifyByContent(bytes, null, out OfficeImageInfo info) &&
         info.Format == OfficeImageFormat.Svg);

    private static OfficeRasterImage ApplyImageOpacity(OfficeRasterImage image, double opacity) {
        var result = new OfficeRasterImage(image.Width, image.Height);
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                OfficeColor pixel = image.GetPixel(x, y);
                byte alpha = (byte)Math.Round(pixel.A * opacity);
                result.SetPixel(x, y, OfficeColor.FromRgba(pixel.R, pixel.G, pixel.B, alpha));
            }
        }

        return result;
    }

}
