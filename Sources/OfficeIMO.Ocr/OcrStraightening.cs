using OfficeIMO.Drawing;

namespace OfficeIMO.Ocr;

/// <summary>Recognition of a picture that may lean or lie on its side, and what was done to it.</summary>
internal sealed class OcrStraightenedResult {
    private readonly double _sourceDpiX, _sourceDpiY;

    internal OcrStraightenedResult(OcrResult result, OcrRequest request, bool exceedsLimits) {
        Result = result; Request = request; ExceedsLimits = exceedsLimits;
    }
    internal OcrStraightenedResult(OcrResult result, OcrStraightenedPicture picture, bool exceedsLimits) : this(result, picture.Request, exceedsLimits) {
        Report = picture.Report; ClockwiseTurns = picture.ClockwiseTurns; _sourceDpiX = picture.SourceDpiX; _sourceDpiY = picture.SourceDpiY;
    }
    /// <summary>What the engine returned. Positions are those of <see cref="Request"/>.</summary>
    internal OcrResult Result { get; }
    /// <summary>The request that gave the result.</summary>
    internal OcrRequest Request { get; }
    /// <summary>The geometry of the straightened picture, or null when the engine got the picture as it was.</summary>
    internal OfficeScanProcessingReport? Report { get; }
    internal int ClockwiseTurns { get; }
    /// <summary>A limit kept the picture from being straightened as far as its text asks for, or the original from being read too.</summary>
    internal bool ExceedsLimits { get; private set; }

    internal OcrStraightenedResult WithLimits(bool exceedsLimits) {
        ExceedsLimits = exceedsLimits;
        return this;
    }

    internal string? Describe() => Report == null ? null : string.Format(System.Globalization.CultureInfo.InvariantCulture,
        "The picture was turned clockwise by {0} degrees for recognition. Positions are those of the original picture.",
        Math.Round(ClockwiseTurns * 90D + Report.AppliedDeskewDegrees, 2));

    /// <summary>Moves the positions of the result from the straightened picture back into the original one.</summary>
    internal void MapSpansToSource() {
        if (Report == null) return;
        foreach (OcrTextSpan span in Result.Spans ?? Array.Empty<OcrTextSpan>()) {
            if (span?.Region is not OcrRegion region) continue;
            double left = 0D, top = 0D, scaleX = 1D, scaleY = 1D, sourceScaleX = 1D, sourceScaleY = 1D;
            if (span.CoordinateUnit == OcrCoordinateUnit.Normalized) {
                (scaleX, scaleY, sourceScaleX, sourceScaleY) = (Report.Width, Report.Height, Report.SourceWidth, Report.SourceHeight);
            } else if (span.CoordinateUnit == OcrCoordinateUnit.Points) {
                if (Request.Region is { Width: > 0D, Height: > 0D } area && Request.RegionCoordinateUnit == OcrCoordinateUnit.Points) {
                    (left, top) = (area.X, area.Y);
                    scaleX = sourceScaleX = Report.Width / area.Width;
                    scaleY = sourceScaleY = Report.Height / area.Height;
                } else {
                    // Without a place on a page, points follow from the resolution that the picture was sent with.
                    (sourceScaleX, sourceScaleY) = (_sourceDpiX / 72D, _sourceDpiY / 72D);
                    (scaleX, scaleY) = ClockwiseTurns % 2 == 0 ? (sourceScaleX, sourceScaleY) : (sourceScaleY, sourceScaleX);
                }
            }
            OfficePoint[] corners = new[] { (region.X, region.Y), (region.X + region.Width, region.Y), (region.X + region.Width, region.Y + region.Height), (region.X, region.Y + region.Height) }
                .Select(corner => Report.ProcessedToSource.TransformPoint(new OfficePoint((corner.Item1 - left) * scaleX, (corner.Item2 - top) * scaleY))).ToArray();
            double minimumX = Clamp(corners.Min(static corner => corner.X), Report.SourceWidth), maximumX = Clamp(corners.Max(static corner => corner.X), Report.SourceWidth);
            double minimumY = Clamp(corners.Min(static corner => corner.Y), Report.SourceHeight), maximumY = Clamp(corners.Max(static corner => corner.Y), Report.SourceHeight);
            span.Region = new OcrRegion {
                X = left + minimumX / sourceScaleX, Y = top + minimumY / sourceScaleY,
                Width = (maximumX - minimumX) / sourceScaleX, Height = (maximumY - minimumY) / sourceScaleY
            };
        }

        static double Clamp(double value, double maximum) => Math.Min(maximum, Math.Max(0D, value));
    }
}

/// <summary>A picture that was turned or straightened for the engine.</summary>
internal sealed class OcrStraightenedPicture {
    internal OcrStraightenedPicture(OcrRequest request, OfficeScanProcessingReport report, int clockwiseTurns, double sourceDpiX, double sourceDpiY) {
        Request = request; Report = report; ClockwiseTurns = clockwiseTurns; SourceDpiX = sourceDpiX; SourceDpiY = sourceDpiY;
    }
    internal OcrRequest Request { get; }
    internal OfficeScanProcessingReport Report { get; }
    internal int ClockwiseTurns { get; }
    /// <summary>The resolution of the original picture, which the straightened one was given too.</summary>
    internal double SourceDpiX { get; }
    internal double SourceDpiY { get; }
}

/// <summary>
/// Recognizes pictures that lean or lie on their side. The lean is measured in the pixels. Whether a page is turned is decided
/// by the engine, which is asked only when the lines run from top to bottom or when it could not read clear lines of text.
/// </summary>
internal sealed class OcrStraightening {
    /// <summary>Engines read a smaller lean as well as a straight page, and resampling costs some sharpness.</summary>
    internal const double MinimumDegrees = 1.1D;
    private const double MinimumSidewaysConfidence = 0.1D;
    // Upside-down text comes back as letters that hardly any engine is sure of.
    private const double WeakConfidence = 0.65D;

    private readonly Func<OcrRequest, CancellationToken, Task<OcrResult>> _recognize;
    private readonly bool _canDetectTurns, _acceptsPng, _acceptsJpeg;

    internal OcrStraightening(OcrEngineExecution engine, Func<OcrRequest, CancellationToken, Task<OcrResult>> recognize) {
        _recognize = recognize;
        OcrEngineCapabilities capabilities = engine.Capabilities;
        _canDetectTurns = capabilities.SupportsOrientationDetection;
        _acceptsPng = capabilities.SupportsMediaType("image/png");
        _acceptsJpeg = capabilities.SupportsMediaType("image/jpeg");
    }

    internal double MinimumOrientationConfidence { get; set; } = 0.2D;
    /// <summary>Pixels, memory and work that straightening may take. A picture that needs more is only turned or recognized as it is.</summary>
    internal OfficeScanProcessingOptions Limits { get; set; } = new();
    /// <summary>Longest encoded picture that may be sent.</summary>
    internal long MaximumPayloadBytes { get; set; } = long.MaxValue;
    /// <summary>Asks whether so many bytes may be sent beyond those of the original picture.</summary>
    internal Func<long, bool> TryReserveBytes { get; set; } = static _ => true;
    /// <summary>A limit got in the way of the last picture, also when its recognition failed.</summary>
    internal bool ExceedsLimits { get; private set; }

    /// <param name="request">The original picture. It isn't changed.</param>
    /// <param name="knownTurns">Clockwise quarter-turns that make the picture upright, when that was established before.</param>
    /// <param name="cancellationToken">Cancels analysis and recognition.</param>
    internal async Task<OcrStraightenedResult> RecognizeAsync(OcrRequest request, int? knownTurns, CancellationToken cancellationToken) {
        ExceedsLimits = false;
        (OfficeScanProcessor.TextLineEstimate lines, bool measured) = Measure(request, cancellationToken);
        bool leans = lines.Confidence >= Limits.MinimumDeskewConfidence && Math.Abs(lines.Degrees) >= MinimumDegrees &&
            Math.Abs(lines.Degrees) < Limits.MaximumDeskewAngleDegrees - 0.1D;
        bool canTurn = measured && knownTurns == null && _canDetectTurns && lines.Confidence >= Limits.MinimumDeskewConfidence;
        int turns = knownTurns ?? 0;
        bool asked = canTurn && lines.SidewaysConfidence >= MinimumSidewaysConfidence;
        if (asked) turns = await DetectTurnsAsync(request).ConfigureAwait(false);

        // The bytes of the original picture are reserved already.
        OcrStraightenedPicture? picture = Prepare(turns, leans, request.Payload.LongLength);
        OcrResult? result = null;
        if (picture != null) {
            try {
                result = await _recognize(picture.Request, cancellationToken).ConfigureAwait(false);
            } catch (Exception exception) when (exception is not (OutOfMemoryException or OcrEngineTimeoutException) && !cancellationToken.IsCancellationRequested) {
                // An engine can refuse the changed picture, for instance because it became larger. It gets the one it would have
                // got without straightening, which for a caller that knows the turns is the turned one.
                OcrStraightenedPicture? plain = knownTurns > 0 && leans ? Prepare(turns, deskew: false, reservedBytes: 0L) : null;
                if (plain == null) {
                    if (knownTurns > 0) throw;
                    if (!TryReserveBytes(request.Payload.LongLength)) {
                        ExceedsLimits = true;
                        throw;
                    }
                }
                picture = plain;
            }
        }
        result ??= await _recognize(picture?.Request ?? request, cancellationToken).ConfigureAwait(false);
        OcrStraightenedResult best = picture == null ? new OcrStraightenedResult(result, request, ExceedsLimits) : new OcrStraightenedResult(result, picture, ExceedsLimits);
        if (!IsWeak(result)) return best;
        if (canTurn && !asked) {
            turns = await DetectTurnsAsync(picture?.Request ?? request).ConfigureAwait(false);
            if (turns != 0 && Prepare(turns, leans, reservedBytes: 0L) is { } turned &&
                await TryRecognizeAsync(turned.Request, cancellationToken).ConfigureAwait(false) is { } second && GetRecognizedAmount(second) > GetRecognizedAmount(result)) {
                best = new OcrStraightenedResult(second, turned, leans && turned.Report.AppliedDeskewDegrees == 0D);
                if (!IsWeak(second)) return best;
            } else {
                best = best.WithLimits(ExceedsLimits);
            }
        }
        // The engine can fail on a changed picture for reasons of its own, so the original one gets its chance.
        if (picture == null || knownTurns > 0) return best;
        if (!TryReserveBytes(request.Payload.LongLength)) {
            ExceedsLimits = true;
            return best.WithLimits(true);
        }
        OcrResult? original = await TryRecognizeAsync(request, cancellationToken).ConfigureAwait(false);
        return original != null && GetRecognizedAmount(original) > GetRecognizedAmount(best.Result) ? new OcrStraightenedResult(original, request, ExceedsLimits) : best;

        // Straightening needs a larger picture than a quarter-turn, so a limit that it exceeds can still allow the turn.
        OcrStraightenedPicture? Prepare(int quarterTurns, bool deskew, long reservedBytes) {
            if (quarterTurns == 0 && !deskew) return null;
            OcrStraightenedPicture? prepared = Straighten(request, quarterTurns, deskew, cancellationToken);
            if (prepared != null && TryReserveBytes(Math.Max(0L, prepared.Request.Payload.LongLength - reservedBytes))) return prepared;
            ExceedsLimits = true;
            return deskew ? Prepare(quarterTurns, deskew: false, reservedBytes) : null;
        }

        async Task<int> DetectTurnsAsync(OcrRequest upright) {
            if (!TryReserveBytes(upright.Payload.LongLength)) {
                ExceedsLimits = true;
                return 0;
            }
            OcrRequest detection = Copy(upright, upright.Payload);
            detection.Operation = OcrOperation.DetectOrientation;
            OcrOrientationResult? orientation = (await TryRecognizeAsync(detection, cancellationToken).ConfigureAwait(false))?.Orientation;
            return orientation != null && orientation.ClockwiseRotationDegrees is 90 or 180 or 270 &&
                orientation.Confidence >= MinimumOrientationConfidence && orientation.Confidence <= 1D ? orientation.ClockwiseRotationDegrees / 90 : 0;
        }
    }

    private (OfficeScanProcessor.TextLineEstimate Lines, bool Measured) Measure(OcrRequest request, CancellationToken token) {
        if ((!_acceptsPng && !_acceptsJpeg) || Decode(request, token) is not OfficeRasterImage image) return default;
        try {
            return (OfficeScanProcessor.EstimateTextLines(image, Limits, token), true);
        } catch (OfficeLimitExceededException) {
            ExceedsLimits = true;
            return default;
        }
    }

    // A file with several pages is recognized as a whole, so it stays as it is.
    private OfficeRasterImage? Decode(OcrRequest request, CancellationToken token) {
        try {
            return OfficeRasterImage.Load(request.Payload, new OfficeRasterDecodeOptions {
                MaxDecodedPixels = Math.Min(Limits.MaxPixels, Limits.MaxWorkingBytes / 4L), ApplyExifOrientation = false, FrameLossPolicy = OfficeRasterFrameLossPolicy.RejectMultipleFrames
            }, token);
        } catch (Exception error) when (error is InvalidDataException or OfficeRasterDecodeException) {
            // The engine can know a format that has no decoder here, such as HEIC.
            return null;
        } catch (OfficeLimitExceededException) {
            ExceedsLimits = true;
            return null;
        }
    }

    private OcrStraightenedPicture? Straighten(OcrRequest request, int turns, bool deskew, CancellationToken token) {
        if (Decode(request, token) is not OfficeRasterImage image) return null;
        OfficeScanProcessingOptions options = Limits.Clone();
        options.ClockwiseQuarterTurns = turns;
        options.Deskew = deskew;
        options.NormalizeBackground = false;
        options.ColorMode = OfficeScanColorMode.PreserveColor;
        try {
            OfficeScanProcessingResult processed = OfficeScanProcessor.Process(image, options, token);
            bool jpeg = _acceptsJpeg && (!_acceptsPng || string.Equals(request.MediaType, "image/jpeg", StringComparison.OrdinalIgnoreCase));
            OfficeImageResolution? resolution = image.Metadata?.Resolution;
            double dpiX = resolution?.PhysicalDpiX ?? 96D, dpiY = resolution?.PhysicalDpiY ?? 96D;
            (double sentDpiX, double sentDpiY) = turns % 2 == 0 ? (dpiX, dpiY) : (dpiY, dpiX);
            byte[] payload = OfficeRasterImageEncoder.Encode(processed.Image, jpeg ? OfficeImageExportFormat.Jpeg : OfficeImageExportFormat.Png,
                new OfficeRasterEncodingOptions { Png = { DpiX = sentDpiX, DpiY = sentDpiY }, Jpeg = { DpiX = sentDpiX, DpiY = sentDpiY } }, cancellationToken: token);
            if (payload.LongLength > MaximumPayloadBytes) return null;
            OcrRequest copy = Copy(request, payload);
            copy.MediaType = jpeg ? "image/jpeg" : "image/png";
            if (copy.FileName != null) copy.FileName = Path.ChangeExtension(copy.FileName, jpeg ? ".jpg" : ".png");
            copy.PixelWidth = processed.Image.Width;
            copy.PixelHeight = processed.Image.Height;
            if (request.Region is { } region) {
                copy.Region = new OcrRegion {
                    X = region.X, Y = region.Y,
                    Width = processed.Image.Width * region.Width / image.Width, Height = processed.Image.Height * region.Height / image.Height
                };
            }
            return new OcrStraightenedPicture(copy, processed.Report, turns, dpiX, dpiY);
        } catch (OfficeLimitExceededException) {
            return null;
        }
    }

    // The picture can be read without this extra call, so its failure isn't that of the recognition.
    private async Task<OcrResult?> TryRecognizeAsync(OcrRequest request, CancellationToken token) {
        try {
            return await _recognize(request, token).ConfigureAwait(false);
        } catch (Exception exception) when (!token.IsCancellationRequested && exception is not OutOfMemoryException) {
            return null;
        }
    }

    private static bool IsWeak(OcrResult result) {
        double characters = 0D, sure = 0D;
        foreach (OcrTextSpan span in result.Spans ?? Array.Empty<OcrTextSpan>()) {
            if (span is not { Level: OcrTextSpanLevel.Word, Confidence: { } confidence } || string.IsNullOrWhiteSpace(span.Text)) continue;
            characters += span.Text.Length;
            sure += span.Text.Length * confidence;
        }
        if (characters > 0D) return sure / characters < WeakConfidence;
        return result.Confidence is { } overall ? overall < WeakConfidence : string.IsNullOrWhiteSpace(result.Text);
    }

    private static double GetRecognizedAmount(OcrResult result) {
        double amount = 0D;
        bool words = false;
        foreach (OcrTextSpan span in result.Spans ?? Array.Empty<OcrTextSpan>()) {
            if (span is not { Level: OcrTextSpanLevel.Word, Confidence: { } confidence } || string.IsNullOrWhiteSpace(span.Text)) continue;
            words = true;
            amount += span.Text.Length * confidence;
        }
        return words ? amount : (result.Text?.Length ?? 0) * (result.Confidence ?? 1D);
    }

    private static OcrRequest Copy(OcrRequest request, byte[] payload) => new() {
        Operation = request.Operation, Payload = payload, MediaType = request.MediaType, FileName = request.FileName,
        SourceId = request.SourceId, SourceName = request.SourceName, CandidateId = request.CandidateId, CandidateKind = request.CandidateKind,
        PageNumber = request.PageNumber, PixelWidth = request.PixelWidth, PixelHeight = request.PixelHeight,
        Region = request.Region, RegionCoordinateUnit = request.RegionCoordinateUnit,
        Language = request.Language, ProviderOptions = request.ProviderOptions
    };
}
