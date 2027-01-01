using OfficeIMO.Drawing;
using OfficeIMO.Ocr;

namespace OfficeIMO.Pdf.Ocr;

internal static partial class PdfOcr {
    private sealed class PreparedPage {
        internal PreparedPage(double width, double height) { SourceWidth = width; SourceHeight = height; }
        internal double SourceWidth { get; }
        internal double SourceHeight { get; }
        internal OfficeTransform PointsToSource { get; set; } = OfficeTransform.Identity;
        internal Func<OfficePoint, OfficePoint>? PreparedToOriginal { get; set; }
        internal bool HasGeometryTransform => Report != null || PreparedToOriginal != null;
        internal double? RecognitionWidth { get; set; }
        internal double? RecognitionHeight { get; set; }
        internal OfficeScanProcessingReport? Report { get; set; }
        internal int DetectedTurns { get; set; }
        internal List<string> Diagnostics { get; } = new List<string>();
        internal List<PdfOcrProviderDiagnostic> ProviderDiagnostics { get; } = new List<PdfOcrProviderDiagnostic>();
    }

    private static async Task<PreparedPage> PreparePageAsync(OcrRequest request, OcrEngineExecution? engine,
        PdfOcrMergeOptions options, CancellationToken token, Action<Exception>? providerFailed = null) {
        var prepared = new PreparedPage(request.Region!.Width, request.Region.Height);
        PrepareRegionAndPerspective(request, options, prepared, token);
        EnsurePreparedMediaSupport(request, engine);
        if (options.ScanProcessing == null && !options.DetectOrientation) return prepared;
        int detectedTurns = 0;
        if (options.DetectOrientation) {
            if (engine == null || !engine.Capabilities.SupportsOrientationDetection) {
                prepared.Diagnostics.Add("ocr-orientation-unsupported: The provider does not detect orientation; retained the source orientation.");
            } else {
                var orientationRequest = new OcrRequest {
                    Operation = OcrOperation.DetectOrientation,
                    Payload = request.Payload,
                    MediaType = request.MediaType,
                    FileName = request.FileName,
                    SourceId = request.SourceId,
                    SourceName = request.SourceName,
                    CandidateId = request.CandidateId,
                    CandidateKind = request.CandidateKind,
                    PageNumber = request.PageNumber,
                    PixelWidth = request.PixelWidth,
                    PixelHeight = request.PixelHeight,
                    Region = request.Region,
                    RegionCoordinateUnit = request.RegionCoordinateUnit,
                    Language = request.Language,
                    ProviderOptions = request.ProviderOptions
                };
                OcrResult detection;
                try {
                    detection = await RecognizeWithLifetimeAsync(engine, orientationRequest, options, token).ConfigureAwait(false);
                } catch (Exception exception) {
                    providerFailed?.Invoke(exception);
                    throw;
                }
                // Use the same diagnostic count, length, metadata, and provider-result bounds as recognition.
                ProjectedOcrResult projected = ProjectResult(detection, request, engine.Id, options, token);
                prepared.Diagnostics.AddRange(projected.Diagnostics);
                prepared.ProviderDiagnostics.AddRange(projected.ProviderDiagnostics);
                OcrOrientationResult? orientation = detection.Orientation;
                if (orientation != null && orientation.ClockwiseRotationDegrees is 0 or 90 or 180 or 270 &&
                    IsFinite(orientation.Confidence) && orientation.Confidence >= options.MinOrientationConfidence && orientation.Confidence <= 1D) {
                    detectedTurns = orientation.ClockwiseRotationDegrees / 90;
                    prepared.Diagnostics.Add("ocr-orientation: Accepted provider clockwise correction " + orientation.ClockwiseRotationDegrees + " degrees.");
                } else {
                    prepared.Diagnostics.Add("ocr-orientation-inconclusive: Retained source orientation because provider evidence was missing, invalid, or below the confidence threshold.");
                }
            }
        }
        prepared.DetectedTurns = detectedTurns;
        if (options.ScanProcessing == null && (detectedTurns == 0 || StraightensScans(options))) return prepared;
        OfficeScanProcessingOptions scanOptions = options.ScanProcessing?.Clone() ?? new OfficeScanProcessingOptions {
            Deskew = false,
            NormalizeBackground = false,
            ColorMode = OfficeScanColorMode.PreserveColor
        };
        if (scanOptions.ClockwiseQuarterTurns < 0 || scanOptions.ClockwiseQuarterTurns > 3)
            throw new ArgumentOutOfRangeException(nameof(scanOptions.ClockwiseQuarterTurns));
        scanOptions.ClockwiseQuarterTurns = (scanOptions.ClockwiseQuarterTurns + detectedTurns) % 4;
        int originalWidth = request.PixelWidth!.Value, originalHeight = request.PixelHeight!.Value;
        double originalPointWidth = request.Region!.Width, originalPointHeight = request.Region.Height;
        try {
            // Reject optional cleanup before decoding when the caller's processing budget cannot hold its input.
            long sourcePixels = (long)originalWidth * originalHeight;
            if (sourcePixels > scanOptions.MaxPixels || sourcePixels * 4L > scanOptions.MaxWorkingBytes) {
                prepared.Diagnostics.Add("ocr-scan-limit: Retained the original rendered image because its decoded input exceeds the scan-processing budget.");
                return prepared;
            }
            var decodeOptions = new OfficeRasterDecodeOptions {
                MaxDecodedPixels = scanOptions.MaxPixels,
                CancellationToken = token
            };
            if (!OfficeRasterImageDecoder.TryDecode(request.Payload, decodeOptions, out OfficeRasterImage? original, out _) || original == null)
                throw new NotSupportedException("The rendered PNG could not be decoded for scan processing.");
            OfficeScanProcessingResult processed = OfficeScanProcessor.Process(original, scanOptions, token);
            byte[] payload = EncodePreparedPng(processed.Image, processed.Image.Width * originalPointWidth / originalWidth,
                processed.Image.Height * originalPointHeight / originalHeight, options, token);
            prepared.Report = processed.Report;
            if (scanOptions.Deskew && processed.Report.AppliedDeskewDegrees == 0D && Math.Abs(processed.Report.DetectedSkewDegrees) >= 0.5D) {
                prepared.Diagnostics.Add(string.Format(System.Globalization.CultureInfo.InvariantCulture,
                    "ocr-skew-uncorrected: The page seems to lean by {0:0.#} degrees, which was not corrected because the confidence of {1:0.##} is too low or the angle is not below MaximumDeskewAngleDegrees.",
                    processed.Report.DetectedSkewDegrees, processed.Report.DeskewConfidence));
            }
            prepared.PointsToSource = OfficeTransform.Scale(originalWidth / originalPointWidth, originalHeight / originalPointHeight)
                .Then(processed.Report.ProcessedToSource)
                .Then(OfficeTransform.Scale(originalPointWidth / originalWidth, originalPointHeight / originalHeight));
            SetPreparedPngPayload(request, payload);
            request.PixelWidth = processed.Image.Width; request.PixelHeight = processed.Image.Height;
            request.Region = new OcrRegion {
                Width = processed.Image.Width * originalPointWidth / originalWidth,
                Height = processed.Image.Height * originalPointHeight / originalHeight
            };
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.ScanProcessing) {
            prepared.Diagnostics.Add("ocr-scan-limit: Retained the original rendered image. " + exception.Message);
        }
        EnsurePreparedMediaSupport(request, engine);
        if (prepared.Diagnostics.Count > options.MaxDiagnosticsPerPage)
            throw PdfReadLimit.Exceeded(nameof(options.MaxDiagnosticsPerPage), options.MaxDiagnosticsPerPage, prepared.Diagnostics.Count);
        EnsureCharacters(prepared.Diagnostics, options.MaxDiagnosticCharactersPerPage, nameof(options.MaxDiagnosticCharactersPerPage));
        return prepared;
    }

    private static bool StraightensScans(PdfOcrMergeOptions options) => options.StraightenScans && options.ScanProcessing == null && options.Perspective == null;

    /// <summary>Recognizes a prepared page and records the geometry of the picture that the words were found in.</summary>
    private static async Task<(OcrResult Result, OcrRequest Request)> RecognizePreparedAsync(OcrRequest request, PreparedPage prepared, OcrEngineExecution engine,
        PdfOcrMergeOptions options, CancellationToken token) {
        OcrResult result;
        if (!StraightensScans(options)) {
            result = await RecognizeWithLifetimeAsync(engine, request, options, token).ConfigureAwait(false);
        } else {
            var straightening = new OcrStraightening(engine, (call, cancellation) => RecognizeWithLifetimeAsync(engine, call, options, cancellation)) {
                MinimumOrientationConfidence = options.MinOrientationConfidence,
                MaximumPayloadBytes = options.MaxRenderedBytesPerPage
            };
            straightening.Limits.MaxPixels = Math.Min(straightening.Limits.MaxPixels, options.MaxPixelsPerPage);
            OcrStraightenedResult straightened = await straightening.RecognizeAsync(request,
                options.DetectOrientation ? prepared.DetectedTurns : null, token).ConfigureAwait(false);
            result = straightened.Result;
            if (straightened.Report is { } report) {
                double pointsPerPixelX = request.Region!.Width / report.SourceWidth, pointsPerPixelY = request.Region.Height / report.SourceHeight;
                prepared.Report = report;
                prepared.PointsToSource = OfficeTransform.Scale(1D / pointsPerPixelX, 1D / pointsPerPixelY)
                    .Then(report.ProcessedToSource).Then(OfficeTransform.Scale(pointsPerPixelX, pointsPerPixelY));
                prepared.Diagnostics.Add("ocr-image-straightened: " + straightened.Describe());
                request = straightened.Request;
            }
            if (straightened.ExceedsLimits) {
                prepared.Diagnostics.Add("ocr-scan-limit: The page may still lean or be turned, because a pixel, memory or size limit kept it from being straightened further or read again.");
            }
        }
        if (prepared.HasGeometryTransform) {
            prepared.RecognitionWidth = request.Region!.Width;
            prepared.RecognitionHeight = request.Region.Height;
        }
        return (result, request);
    }

    private static void SetPreparedPngPayload(OcrRequest request, byte[] payload) {
        request.Payload = payload;
        request.MediaType = "image/png";
        if (request.FileName is not null) request.FileName = System.IO.Path.ChangeExtension(request.FileName, ".png");
    }

    private static void EnsurePreparedMediaSupport(OcrRequest request, OcrEngineExecution? engine) {
        if (engine is not null && !engine.Capabilities.SupportsMediaType(request.MediaType))
            throw new NotSupportedException("The OCR provider does not support the prepared image media type: " + request.MediaType);
    }

    private static PdfSelectionQuad MapWordGeometry(double x, double y, double width, double height, PreparedPage? prepared) {
        OfficeTransform transform = prepared?.PointsToSource ?? OfficeTransform.Identity;
        PdfSelectionPoint Map(double px, double py) {
            OfficePoint point = transform.TransformPoint(new OfficePoint(px, py));
            if (prepared?.PreparedToOriginal != null) point = prepared.PreparedToOriginal(point);
            return new PdfSelectionPoint(point.X, point.Y);
        }
        return new PdfSelectionQuad(Map(x, y), Map(x + width, y), Map(x + width, y + height), Map(x, y + height));
    }
}
