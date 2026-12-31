using OfficeIMO.Drawing;
using OfficeIMO.Ocr;

namespace OfficeIMO.Pdf.Ocr;

internal static partial class PdfOcr {
    internal static async Task<PdfSearchableOcrReview> RecognizeImageAsync(
        PdfImageDocumentSource image, IOcrEngine engine, PdfOcrMergeOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(image, nameof(image));
        Guard.NotNull(engine, nameof(engine));
        cancellationToken.ThrowIfCancellationRequested();
        PdfOcrMergeOptions effective = options?.Clone() ?? new PdfOcrMergeOptions { ReconstructLayout = true };
        effective.Validate();
        IReadOnlyList<int> selected = effective.GetSelectedPages(1);
        if (selected.Count != 1 || selected[0] != 1)
            throw new ArgumentException("Standalone image recognition requires page 1 exactly once.", nameof(options));
        if (image.EncodedByteLength > effective.MaxRenderedBytesPerPage)
            throw PdfReadLimit.Exceeded(nameof(effective.MaxRenderedBytesPerPage), effective.MaxRenderedBytesPerPage, image.EncodedByteLength);

        byte[] bytes = image.ToBytes(cancellationToken);
        var decodeOptions = new OfficeRasterDecodeOptions {
            MaxDecodedPixels = Math.Min(effective.MaxPixelsPerPage, 50_000_000L),
            FrameLossPolicy = OfficeRasterFrameLossPolicy.RejectMultipleFrames,
            ImageCodec = effective.ImageCodec,
            CancellationToken = cancellationToken
        };
        decodeOptions.MaxEncodedBytes = (int)Math.Min(effective.MaxRenderedBytesPerPage, decodeOptions.MaxEncodedBytes);
        if (!OfficeRasterImageDecoder.TryDecode(bytes, decodeOptions, out _, out OfficeRasterDecodeInfo decoded))
            throw new NotSupportedException(decoded.Diagnostic ?? "The image is malformed, unsupported, or exceeds recognition limits.");

        // Reuse the composition owner's orientation and embedding decisions. No page rendering or resampling
        // occurs before recognition; the PDF snapshot supplies geometry and subsequent searchable output only.
        PdfDocument.PreparedImage preparedImage = PdfDocument.PrepareImageDocumentSource(bytes, cancellationToken);
        OfficeImageInfo info = preparedImage.Info;
        // A camera or scanner can store the pixels turned and record how they are seen. The page shows them upright, so the
        // provider gets them upright too. A format that was converted for the PDF has lost that record.
        byte[] upright = TurnUpright(preparedImage, decodeOptions, effective, cancellationToken);
        byte[] pageImage = preparedImage.WasTranscoded ? upright : preparedImage.Data;
        PdfDocument source = PdfDocument.CreateFromImages(
            new[] { new PdfImageDocumentSource(pageImage, image.Name) },
            new ImagePdfExportOptions { MaxEncodedImageBytes = effective.MaxRenderedBytesPerPage }, cancellationToken);
        PdfReadDocument readDocument = PdfReadDocument.Open(source.GetBytesForOperation(cancellationToken), source.ReadOptions, cancellationToken);
        PdfDocumentReadResult native = PdfDocumentReadEngine.Read(readDocument, effective.ReadOptions,
            out IReadOnlyList<PdfUnderstandingPageResult> analyses, cancellationToken);
        PdfLogicalPage page = native.Pages.Single();
        (double width, double height) = page.GetVisualPageSize();
        OcrEngineExecution execution = OcrEngineRunner.CreateExecution(engine);
        byte[] payload = upright;
        string mediaType = info.ContentType;
        if (!execution.Capabilities.SupportsMediaType(mediaType)) {
            EnsurePngSupport(execution.Capabilities);
            if (!OfficeRasterImageDecoder.TryDecode(payload, decodeOptions, out OfficeRasterImage? raster, out _) || raster == null)
                throw new NotSupportedException("The image could not be normalized to the provider's supported PNG input.");
            payload = OfficeRasterImageEncoder.Encode(raster, OfficeImageExportFormat.Png, options: null,
                maxEncodedBytes: effective.MaxRenderedBytesPerPage, cancellationToken: cancellationToken);
            mediaType = "image/png";
        }
        var request = new OcrRequest {
            Payload = payload, MediaType = mediaType,
            FileName = "image-page-1" + (mediaType == "image/jpeg" ? ".jpg" : ".png"),
            SourceName = effective.SourceName ?? image.Name, SourceId = effective.SourceId,
            CandidateId = "image-page-1", CandidateKind = "image", PageNumber = 1,
            PixelWidth = info.Width, PixelHeight = info.Height,
            Region = new OcrRegion { Width = width, Height = height }, RegionCoordinateUnit = OcrCoordinateUnit.Points,
            Language = effective.Language, ProviderOptions = effective.ProviderOptions
        };
        PreparedPage prepared = await PreparePageAsync(request, execution, effective, cancellationToken).ConfigureAwait(false);
        if (prepared.HasGeometryTransform) {
            prepared.RecognitionWidth = request.Region!.Width;
            prepared.RecognitionHeight = request.Region.Height;
        }
        OcrResult recognized = await execution.RecognizeAsync(request, effective.ProviderTimeout,
            new OcrResultCaptureLimits(effective.MaxOcrSpansPerPage, effective.MaxDiagnosticsPerPage, 0), cancellationToken).ConfigureAwait(false);
        ProjectedOcrResult projected = ProjectResult(recognized, request, execution.Id, effective, cancellationToken, prepared);
        if (prepared.Diagnostics.Count > 0) {
            string[] diagnostics = prepared.Diagnostics.Concat(projected.Diagnostics).ToArray();
            if (diagnostics.Length > effective.MaxDiagnosticsPerPage)
                throw PdfReadLimit.Exceeded(nameof(effective.MaxDiagnosticsPerPage), effective.MaxDiagnosticsPerPage, diagnostics.Length);
            EnsureCharacters(diagnostics, effective.MaxDiagnosticCharactersPerPage, nameof(effective.MaxDiagnosticCharactersPerPage));
            projected = new ProjectedOcrResult(projected.Words, Array.AsReadOnly(diagnostics), projected.Provider,
                projected.Model, projected.Language,
                Array.AsReadOnly(prepared.ProviderDiagnostics.Concat(projected.ProviderDiagnostics).ToArray()));
        }
        PdfOcrPageMergeResult merged = MergePage(page, Array.Empty<PdfSelectionQuad>(), projected, effective, cancellationToken, prepared);
        PdfOcrMergeResult result = BuildMergedResult(readDocument, native, analyses, new[] { merged }, effective, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return new PdfSearchableOcrReview(source, effective, result);
    }

    private static byte[] TurnUpright(PdfDocument.PreparedImage image, OfficeRasterDecodeOptions limits, PdfOcrMergeOptions options, CancellationToken token) {
        OfficeImageOrientation orientation = image.PreparedStream?.Orientation ?? OfficeImageOrientation.Normal;
        if (orientation == OfficeImageOrientation.Normal) return image.Data;
        OfficeRasterDecodeOptions stored = limits.Clone();
        stored.ApplyExifOrientation = false;
        if (!OfficeRasterImageDecoder.TryDecode(image.Data, stored, out OfficeRasterImage? raster, out _) || raster == null)
            throw new NotSupportedException("The image could not be turned upright for recognition.");
        // The size of a prepared image is already the upright one.
        return OfficeRasterImageEncoder.Encode(raster.Orient(orientation, token), image.Info.Format == OfficeImageFormat.Jpeg ? OfficeImageExportFormat.Jpeg : OfficeImageExportFormat.Png,
            new OfficeRasterEncodingOptions {
                Png = { DpiX = image.Info.DpiX, DpiY = image.Info.DpiY },
                Jpeg = { DpiX = image.Info.DpiX, DpiY = image.Info.DpiY }
            }, options.MaxRenderedBytesPerPage, token);
    }
}
