using System.Globalization;

namespace OfficeIMO.Drawing;

/// <summary>Dependency-free, bounded preparation of document scans with reversible coordinate mapping.</summary>
public static partial class OfficeScanProcessor {
    /// <summary>Processes a separately owned image while preserving the source and reporting every requested transformation.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured pixel, buffer, or analysis-work limit cannot be met.</exception>
    public static OfficeScanProcessingResult Process(OfficeRasterImage source, OfficeScanProcessingOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        OfficeScanProcessingOptions effective = (options ?? new OfficeScanProcessingOptions()).Clone();
        effective.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        long sourcePixels = (long)source.Width * source.Height;
        CheckPixels(sourcePixels, effective);
        long analysisBytes = sourcePixels +
            (long)effective.MaxAnalysisSamples * 16L + 64_000L;
        CheckMemory(sourcePixels * 4L + analysisBytes, effective);
        var steps = new List<OfficeScanProcessingStep>();
        double quarterRotation = effective.ClockwiseQuarterTurns * 90D;
        steps.Add(new OfficeScanProcessingStep("orientation", effective.ClockwiseQuarterTurns != 0,
            "Explicit clockwise quarter-turns: " + effective.ClockwiseQuarterTurns.ToString(CultureInfo.InvariantCulture) + "."));
        TextLineEstimate skew = effective.Deskew ? EstimateTextLines(source, effective, cancellationToken) : default;
        bool correctSkew = effective.Deskew && skew.Confidence >= effective.MinimumDeskewConfidence &&
            Math.Abs(skew.Degrees) >= 0.1D && Math.Abs(skew.Degrees) < effective.MaximumDeskewAngleDegrees - 0.1D;
        double correction = correctSkew ? -skew.Degrees : 0D;
        steps.Add(new OfficeScanProcessingStep("deskew", correctSkew,
            !effective.Deskew ? "Deskew was disabled." : correctSkew ? "Applied the confident text-line skew correction." :
            "Retained source orientation: no confident in-range skew correction was found."));
        steps.Add(new OfficeScanProcessingStep("straighten", effective.StraightenDegrees != 0D,
            "Explicit clockwise straightening: " + effective.StraightenDegrees.ToString(CultureInfo.InvariantCulture) + " degrees."));
        OfficeTransform rotation = OfficeTransform.RotateDegrees(quarterRotation + correction + effective.StraightenDegrees);
        var bounds = rotation.TransformRectangleBounds(0D, 0D, source.Width, source.Height);
        int width = checked((int)Math.Ceiling(bounds.Right - bounds.Left - 0.0000001D));
        int height = checked((int)Math.Ceiling(bounds.Bottom - bounds.Top - 0.0000001D));
        CheckPixels((long)width * height, effective);
        OfficeTransform transform = rotation.Then(OfficeTransform.Translate(-bounds.Left, -bounds.Top));
        // Includes retained source, transformation/output buffers, local background buffers, and analysis scratch.
        long workingBytes = Math.Max(sourcePixels * 4L + (long)width * height * 11L + analysisBytes,
            effective.Deskew ? GetTextLineWorkingBytes(source, effective) : 0L);
        CheckMemory(workingBytes, effective);
        OfficeRasterImage output = OfficeRasterResampler.Transform(source, transform, width, height,
            FindEdgeColor(source), cancellationToken);
        ApplyPhotometricCorrections(output, effective, steps, cancellationToken);
        if (effective.MaxDimension.HasValue && Math.Max(width, height) > effective.MaxDimension.Value) {
            double ratio = effective.MaxDimension.Value / (double)Math.Max(width, height);
            int targetWidth = Math.Max(1, (int)Math.Floor(width * ratio));
            int targetHeight = Math.Max(1, (int)Math.Floor(height * ratio));
            if (!OfficeRasterResampler.TryGetHighQualityWorkingSetBytes(width, height, targetWidth, targetHeight,
                    OfficeRasterResamplingMode.Area, sourcePixels * 4L, out long resizeBytes)) {
                throw OfficeScanLimit.Exceeded(nameof(effective.MaxWorkingBytes), effective.MaxWorkingBytes, null,
                    "Scan downsampling exceeds the managed resampling limit.");
            }
            workingBytes = Math.Max(workingBytes, resizeBytes);
            CheckMemory(workingBytes, effective);
            output = OfficeRasterResampler.Resize(output, targetWidth, targetHeight, OfficeRasterResamplingMode.Area,
                OfficeRasterResamplingColorSpace.EncodedSrgb, sourcePixels * 4L, cancellationToken);
            transform = transform.Then(OfficeTransform.Scale(targetWidth / (double)width, targetHeight / (double)height));
            width = targetWidth; height = targetHeight;
            // Area sampling creates gray edge samples; honor the requested final bilevel contract.
            if (effective.ColorMode == OfficeScanColorMode.Bilevel) ApplyBilevel(output, effective.BilevelThreshold, cancellationToken);
            steps.Add(new OfficeScanProcessingStep("downsample", true, "Reduced the longest side using area sampling; no upscaling was performed."));
        } else {
            steps.Add(new OfficeScanProcessingStep("downsample", false, "Retained pixel dimensions; no downsampling was required."));
        }
        (double foreground, bool blank) = MeasureForeground(output, cancellationToken);
        steps.Add(new OfficeScanProcessingStep("blank-page", false, blank ?
            "The image is probably blank. It has been retained for caller review." : "Foreground was detected. The page has been retained."));
        var report = new OfficeScanProcessingReport(source.Width, source.Height, width, height, transform,
            skew.Degrees, correction, skew.Confidence, foreground, blank, workingBytes, steps);
        if (effective.ColorMode != OfficeScanColorMode.Bilevel) source.WithColorProfile(output);
        return new OfficeScanProcessingResult(output, report);
    }

    /// <summary>
    /// Finds the most common color at the edges of a scan. The corners that a rotation uncovers continue in it. White corners
    /// beside darker paper look like the only paper to text recognition, which then takes the page for a picture.
    /// </summary>
    private static OfficeColor FindEdgeColor(OfficeRasterImage image) {
        const int shades = 16;
        var counts = new int[shades];
        var sums = new long[shades, 3];
        byte[] pixels = image.PixelBuffer;
        for (int x = 0; x < image.Width; x++) { Add(x, 0); Add(x, image.Height - 1); }
        for (int y = 0; y < image.Height; y++) { Add(0, y); Add(image.Width - 1, y); }
        int common = shades - 1;
        for (int shade = shades - 1; shade >= 0; shade--) if (counts[shade] > counts[common]) common = shade;
        return OfficeColor.FromRgb(Average(0), Average(1), Average(2));

        byte Average(int channel) => (byte)(sums[common, channel] / counts[common]);

        void Add(int x, int y) {
            int offset = (y * image.Width + x) * 4, shade = Luminance(pixels, offset) * shades / 256;
            counts[shade]++;
            for (int channel = 0; channel < 3; channel++) sums[shade, channel] += CompositeWhite(pixels[offset + channel], pixels[offset + 3]);
        }
    }

    private static void CheckPixels(long pixels, OfficeScanProcessingOptions options) {
        if (pixels <= 0 || pixels > options.MaxPixels) throw OfficeScanLimit.Exceeded(nameof(options.MaxPixels), options.MaxPixels, Math.Max(0L, pixels), "Scan pixel count exceeds MaxPixels.");
    }
    private static void CheckMemory(long bytes, OfficeScanProcessingOptions options) {
        if (bytes > options.MaxWorkingBytes) throw OfficeScanLimit.Exceeded(nameof(options.MaxWorkingBytes), options.MaxWorkingBytes, bytes, "Scan buffers exceed MaxWorkingBytes.");
    }
}