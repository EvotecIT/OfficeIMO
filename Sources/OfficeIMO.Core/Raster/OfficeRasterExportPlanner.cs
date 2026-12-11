using System.Globalization;

namespace OfficeIMO.Drawing;

/// <summary>Resolved raster allocation plan shared by document image exporters.</summary>
internal readonly struct OfficeRasterExportPlan {
    private readonly OfficeRasterEncodingOptions? _encodingOptions;

    internal OfficeRasterExportPlan(
        OfficeRasterScaleLimit limit,
        long maximumPixels,
        int maximumDimension,
        OfficeImageExportDiagnostic? diagnostic,
        OfficeRasterEncodingOptions encodingOptions) {
        Limit = limit;
        MaximumPixels = maximumPixels;
        MaximumDimension = maximumDimension;
        Diagnostic = diagnostic;
        _encodingOptions = encodingOptions ?? throw new ArgumentNullException(nameof(encodingOptions));
    }

    /// <summary>Effective raster scale and dimensions.</summary>
    public OfficeRasterScaleLimit Limit { get; }

    /// <summary>Effective pixel-count ceiling after combining caller and encoder limits.</summary>
    public long MaximumPixels { get; }

    /// <summary>Effective encoder dimension ceiling.</summary>
    public int MaximumDimension { get; }

    /// <summary>Scale-reduction diagnostic, or null when the request fit unchanged.</summary>
    public OfficeImageExportDiagnostic? Diagnostic { get; }

    /// <summary>
    /// Creates detached encoder settings whose density reflects the effective raster scale.
    /// </summary>
    public OfficeRasterEncodingOptions CreateEncodingOptions() =>
        (_encodingOptions ?? new OfficeRasterEncodingOptions()).Clone();
}

/// <summary>Creates overflow-safe raster allocation plans before any image surface is allocated.</summary>
internal static class OfficeRasterExportPlanner {
    /// <summary>
    /// Resolves a raster plan from shared export options and the selected encoder's limits.
    /// </summary>
    public static OfficeRasterExportPlan Resolve(
        double width,
        double height,
        OfficeImageExportFormat format,
        OfficeImageExportOptions options,
        string? source = null) =>
        Resolve(width, height, format, options, options?.MaxRasterPixels ?? 0L, source);

    /// <summary>
    /// Resolves a raster plan with an additional renderer-specific pixel ceiling.
    /// </summary>
    public static OfficeRasterExportPlan Resolve(
        double width,
        double height,
        OfficeImageExportFormat format,
        OfficeImageExportOptions options,
        long rendererMaximumPixels,
        string? source = null) {
        ArgumentNullException.ThrowIfNull(options);
        if (!format.IsRaster()) throw new ArgumentException("A raster output format is required.", nameof(format));
        options.Validate();
        ArgumentOutOfRangeException.ThrowIfLessThan(rendererMaximumPixels, 1L);

        long maximumPixels = Math.Min(
            Math.Min(options.MaxRasterPixels, rendererMaximumPixels),
            OfficeRasterImageEncoder.GetMaximumPixelCount(format));
        int maximumDimension = OfficeRasterImageEncoder.GetMaximumDimension(format);
        double requestedScale = options.GetEffectiveScale(width, height);
        OfficeRasterScaleLimit limit = OfficeRasterScaleLimiter.Resolve(
            width,
            height,
            requestedScale,
            maximumPixels,
            maximumDimension);
        // The encoder density follows the rendered scale: Scale 1 writes the configured density (96 DPI by default)
        // and Scale 2 doubles it. An explicit Resolution is the density at the requested scale, so only a
        // reduction below that scale changes it.
        double densityRatio = options.RasterEncoding.Resolution != null
            ? limit.Scale / options.UnitScale
            : limit.Scale * options.UnitsPerInch / 96D;
        OfficeRasterEncodingOptions encodingOptions = options.RasterEncoding.Resolve(format, densityRatio);

        double minimumDpi = OfficeRasterImageEncoder.GetMinimumDpi(format);
        if (encodingOptions.ResolvedDpiX < minimumDpi || encodingOptions.ResolvedDpiY < minimumDpi) {
            throw new OfficeImageExportLimitException(
                requestedScale,
                CalculateRequestedPixels(width, height, requestedScale),
                maximumPixels,
                maximumDimension,
                format,
                encodingOptions.ResolvedDpiX,
                encodingOptions.ResolvedDpiY,
                minimumDpi);
        }

        if (!limit.WasLimited) {
            return new OfficeRasterExportPlan(
                limit,
                maximumPixels,
                maximumDimension,
                diagnostic: null,
                encodingOptions);
        }

        if (options.RasterOverflowBehavior == OfficeRasterOverflowBehavior.Throw) {
            throw new OfficeImageExportLimitException(
                requestedScale,
                CalculateRequestedPixels(width, height, requestedScale),
                maximumPixels,
                maximumDimension);
        }

        var diagnostic = new OfficeImageExportDiagnostic(
            OfficeImageExportDiagnosticSeverity.Warning,
            OfficeImageExportDiagnosticCodes.RasterScaleReduced,
            "The raster scale was reduced from " + Format(requestedScale) + " to " + Format(limit.Scale) +
            " to satisfy the effective limit of " + maximumPixels.ToString(CultureInfo.InvariantCulture) +
            " pixels and " + maximumDimension.ToString(CultureInfo.InvariantCulture) + " pixels per dimension.",
            source,
            OfficeConversionLossKind.Approximation);
        return new OfficeRasterExportPlan(
            limit,
            maximumPixels,
            maximumDimension,
            diagnostic,
            encodingOptions);
    }

    private static long CalculateRequestedPixels(double width, double height, double scale) {
        double scaledWidth = OfficeRasterScaleLimiter.CeilingPixels(width * scale);
        double scaledHeight = OfficeRasterScaleLimiter.CeilingPixels(height * scale);
        if (double.IsNaN(scaledWidth) || double.IsInfinity(scaledWidth) || scaledWidth > int.MaxValue ||
            double.IsNaN(scaledHeight) || double.IsInfinity(scaledHeight) || scaledHeight > int.MaxValue ||
            scaledWidth <= 0D || scaledHeight <= 0D ||
            scaledWidth > long.MaxValue / scaledHeight) {
            return long.MaxValue;
        }
        return (long)scaledWidth * (long)scaledHeight;
    }

    private static string Format(double value) =>
        value.ToString("0.########", CultureInfo.InvariantCulture);
}
