using System.Text;
using global::ChartForgeX.Primitives;
using global::ChartForgeX.Raster;
using global::ChartForgeX.SvgRaster;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Drawing;

namespace OfficeIMO.ChartForgeX;

/// <summary>Converts ChartForgeX visual artifacts into reusable Office drawing and SVG payloads.</summary>
public static class OfficeVisualConversionExtensions {
    /// <summary>Renders and converts a visual artifact, preserving appearance with vector output or PNG fallback.</summary>
    public static OfficeVisualConversionResult ToOfficeVisual(
        this VisualArtifact artifact,
        OfficeVisualConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(artifact);
        cancellationToken.ThrowIfCancellationRequested();
        options = OfficeVisualConversionOptions.Snapshot(options);
        string svg = artifact.ToSvg(options.RenderOptions);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] svgBytes = Encoding.UTF8.GetBytes(svg);
        OfficeSvgDrawingReaderOptions readerOptions = CreateReaderOptions(options);
        bool imported = OfficeSvgDrawingReader.TryRead(
            svgBytes,
            readerOptions,
            out OfficeDrawing? importedDrawing,
            out int unsupportedFeatureCount);
        double sourceWidth = importedDrawing?.Width ?? artifact.NaturalSize?.Width ?? 1D;
        double sourceHeight = importedDrawing?.Height ?? artifact.NaturalSize?.Height ?? 1D;
        (double widthPoints, double heightPoints) = options.ResolveSize(sourceWidth, sourceHeight);
        var report = new OfficeVisualConversionReport {
            UnsupportedSvgFeatureCount = unsupportedFeatureCount
        };

        OfficeDrawing drawing;
        byte[] placementBytes = svgBytes;
        OfficeImageFormat placementFormat = OfficeImageFormat.Svg;
        if (!imported || importedDrawing == null) {
            report.Warn(OfficeDiagnosticCodes.SvgRasterFallback,
                "The SVG payload could not be imported as an Office drawing; the OfficeDrawing result uses PNG fallback.",
                OfficeConversionLossKind.Approximation);
            RefuseLossEarly(options, report);
            ThrowIfRasterFallbackIsUnsafe(svgBytes, readerOptions);
            placementBytes = RasterizeRenderedSvg(svgBytes, options);
            placementFormat = OfficeImageFormat.Png;
            if (!artifact.NaturalSize.HasValue) {
                RgbaImage raster = RasterImageDecoder.Decode(placementBytes);
                sourceWidth = raster.Width;
                sourceHeight = raster.Height;
                (widthPoints, heightPoints) = options.ResolveSize(sourceWidth, sourceHeight);
            }
            drawing = CreateRasterDrawing(placementBytes, widthPoints, heightPoints, ResolveAlternativeText(artifact));
            report.UsedRasterFallback = true;
        } else if (unsupportedFeatureCount > 0 && options.SvgPolicy == OfficeVisualSvgPolicy.RasterizeWhenNeeded) {
            report.Warn(OfficeDiagnosticCodes.SvgFeaturesRasterized,
                "The SVG importer reported " + unsupportedFeatureCount + " unsupported feature(s); the OfficeDrawing result uses PNG fallback.",
                OfficeConversionLossKind.Approximation);
            RefuseLossEarly(options, report);
            ThrowIfRasterFallbackIsUnsafe(svgBytes, readerOptions);
            placementBytes = RasterizeRenderedSvg(svgBytes, options);
            placementFormat = OfficeImageFormat.Png;
            drawing = CreateRasterDrawing(placementBytes, widthPoints, heightPoints, ResolveAlternativeText(artifact));
            report.UsedRasterFallback = true;
        } else {
            drawing = ScaleDrawing(importedDrawing, widthPoints, heightPoints);
            report.IsVector = true;
            if (unsupportedFeatureCount > 0) {
                report.Warn(OfficeDiagnosticCodes.SvgFeaturesUnsupported,
                    "The vector scene was preserved with " + unsupportedFeatureCount + " unsupported SVG feature(s). Inspect the Office output or choose RasterizeWhenNeeded.",
                    OfficeConversionLossKind.Omission);
            }
        }

        if (HasLinkedRegions(artifact)) {
            report.Warn(OfficeDiagnosticCodes.VisualRegionLinksNotProjected,
                "Artifact region links are retained in the conversion result; image-based Office placements do not create per-region hyperlinks.",
                OfficeConversionLossKind.Omission,
                "regions");
        }

        ApplyOutputPolicy(options, report, svgBytes, placementBytes);
        return new OfficeVisualConversionResult(
            artifact,
            artifact.Id,
            artifact.Title,
            svgBytes,
            placementBytes,
            placementFormat,
            drawing,
            widthPoints,
            heightPoints,
            ResolveAlternativeText(artifact),
            artifact.Accessibility.IsDecorative,
            options.SvgPolicy,
            options.LossPolicy,
            ConvertRegions(artifact, sourceWidth, sourceHeight, widthPoints, heightPoints),
            report);
    }

    /// <summary>Converts a portable SVG source into reusable Office drawing and placement payloads.</summary>
    public static OfficeVisualConversionResult ToOfficeVisual(
        this OfficeVisualSource source,
        OfficeVisualConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        options = OfficeVisualConversionOptions.Snapshot(options);
        byte[] svgBytes = source.SvgBytes;
        OfficeSvgDrawingReaderOptions readerOptions = CreateReaderOptions(options);
        bool imported = OfficeSvgDrawingReader.TryRead(svgBytes, readerOptions, out OfficeDrawing? importedDrawing, out int unsupportedFeatureCount);
        double sourceWidth = importedDrawing?.Width ?? 1D;
        double sourceHeight = importedDrawing?.Height ?? 1D;
        (double widthPoints, double heightPoints) = options.ResolveSize(sourceWidth, sourceHeight);
        var report = new OfficeVisualConversionReport { UnsupportedSvgFeatureCount = unsupportedFeatureCount };
        OfficeDrawing drawing;
        byte[] placementBytes = svgBytes;
        OfficeImageFormat placementFormat = OfficeImageFormat.Svg;
        bool rasterize = !imported || importedDrawing == null || (unsupportedFeatureCount > 0 && options.SvgPolicy == OfficeVisualSvgPolicy.RasterizeWhenNeeded);
        if (rasterize) {
            report.Warn(imported ? OfficeDiagnosticCodes.SvgFeaturesRasterized : OfficeDiagnosticCodes.SvgRasterFallback,
                imported
                    ? "The SVG importer reported " + unsupportedFeatureCount + " unsupported feature(s); the Office result uses PNG fallback."
                    : "The SVG payload could not be imported as an Office drawing; the Office result uses PNG fallback.",
                OfficeConversionLossKind.Approximation);
            RefuseLossEarly(options, report);
            ThrowIfRasterFallbackIsUnsafe(svgBytes, readerOptions);
            placementBytes = SvgRasterizer.ToPng(svgBytes, options: options.RenderOptions?.Raster);
            if (!imported || importedDrawing == null) {
                RgbaImage raster = RasterImageDecoder.Decode(placementBytes);
                (widthPoints, heightPoints) = options.ResolveSize(raster.Width, raster.Height);
            }
            placementFormat = OfficeImageFormat.Png;
            drawing = CreateRasterDrawing(placementBytes, widthPoints, heightPoints, ResolveAlternativeText(source));
            report.UsedRasterFallback = true;
        } else {
            drawing = ScaleDrawing(importedDrawing!, widthPoints, heightPoints);
            report.IsVector = true;
            if (unsupportedFeatureCount > 0) report.Warn(OfficeDiagnosticCodes.SvgFeaturesUnsupported,
                "The vector scene was preserved with " + unsupportedFeatureCount + " unsupported SVG feature(s). Inspect the Office output or choose RasterizeWhenNeeded.",
                OfficeConversionLossKind.Omission);
        }
        ApplyOutputPolicy(options, report, svgBytes, placementBytes);
        return new OfficeVisualConversionResult(
            null,
            source.Id,
            source.Title,
            svgBytes,
            placementBytes,
            placementFormat,
            drawing,
            widthPoints,
            heightPoints,
            ResolveAlternativeText(source),
            source.Decorative,
            options.SvgPolicy,
            options.LossPolicy,
            Array.Empty<OfficeVisualRegion>(),
            report);
    }

    // A refused loss throws before the PNG fallback is rendered.
    private static void RefuseLossEarly(OfficeVisualConversionOptions options, OfficeVisualConversionReport report) {
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
    }

    // The loss policy, the payload limit and progress apply once the conversion knows its result.
    private static void ApplyOutputPolicy(OfficeVisualConversionOptions options, OfficeVisualConversionReport report,
        byte[] svgBytes, byte[] placementBytes) {
        if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        long bytes = svgBytes.LongLength + (ReferenceEquals(placementBytes, svgBytes) ? 0L : placementBytes.LongLength);
        if (bytes > options.MaxOutputBytes) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", options.MaxOutputBytes, message: "The visual payloads take " + bytes.ToString(System.Globalization.CultureInfo.InvariantCulture) +
                " bytes, more than MaxOutputBytes allows.");
        }
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1));
    }

    private static OfficeDrawing ScaleDrawing(OfficeDrawing source, double width, double height) {
        if (Math.Abs(source.Width - width) < 0.000001D && Math.Abs(source.Height - height) < 0.000001D) return source;
        var target = new OfficeDrawing(width, height);
        target.AddEffectDrawing(source, OfficeTransform.Scale(width / source.Width, height / source.Height));
        return target;
    }

    private static OfficeSvgDrawingReaderOptions CreateReaderOptions(OfficeVisualConversionOptions options) {
        var reader = new OfficeSvgDrawingReaderOptions {
            MaxElements = options.MaxSvgElements,
            MaxViewportDimension = options.MaxSvgViewportDimension,
            MaxViewportPixels = options.MaxSvgViewportPixels
        };
        reader.Fonts.AddRange(options.Fonts);
        return reader;
    }

    private static void ThrowIfRasterFallbackIsUnsafe(
        byte[] svgBytes,
        OfficeSvgDrawingReaderOptions configuredOptions) {
        if (OfficeSvgDrawingReader.IsWithinSafetyLimits(svgBytes, configuredOptions)) {
            return;
        }

        var hardLimits = new OfficeSvgDrawingReaderOptions {
            MaxElements = OfficeSvgDrawingReaderOptions.MaxAllowedElements,
            MaxViewportDimension = OfficeSvgDrawingReaderOptions.MaxAllowedViewportDimension,
            MaxViewportPixels = OfficeSvgDrawingReaderOptions.MaxAllowedViewportPixels
        };
        if (!OfficeSvgDrawingReader.IsWithinSafetyLimits(svgBytes, hardLimits)) {
            throw new InvalidOperationException("SVG content is invalid or exceeds the hard import safety limits and cannot be rasterized.");
        }

        string limitName = nameof(OfficeVisualConversionOptions.MaxSvgViewportPixels);
        long limit = (long)configuredOptions.MaxViewportPixels;
        hardLimits.MaxElements = configuredOptions.MaxElements;
        if (!OfficeSvgDrawingReader.IsWithinSafetyLimits(svgBytes, hardLimits)) {
            limitName = nameof(OfficeVisualConversionOptions.MaxSvgElements);
            limit = configuredOptions.MaxElements;
        } else {
            hardLimits.MaxViewportDimension = configuredOptions.MaxViewportDimension;
            if (!OfficeSvgDrawingReader.IsWithinSafetyLimits(svgBytes, hardLimits)) {
                limitName = nameof(OfficeVisualConversionOptions.MaxSvgViewportDimension);
                limit = (long)configuredOptions.MaxViewportDimension;
            }
        }
        throw new OfficeLimitExceededException("chartforgex", limitName, limit, message: "SVG content exceeds the configured import limits. Increase the matching limit only for trusted input.");
    }

    private static byte[] RasterizeRenderedSvg(byte[] svgBytes, OfficeVisualConversionOptions options) =>
        SvgRasterizer.ToPng(svgBytes, options: options.RenderOptions?.Raster);

    private static OfficeDrawing CreateRasterDrawing(
        byte[] png,
        double width,
        double height,
        string alternativeText) {
        var drawing = new OfficeDrawing(width, height);
        drawing.AddImage(
            png,
            "image/png",
            new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, width, height)),
            new OfficeDrawingImageOptions { AltText = alternativeText });
        return drawing;
    }

    private static string ResolveAlternativeText(VisualArtifact artifact) {
        if (artifact.Accessibility.IsDecorative) return string.Empty;
        if (!string.IsNullOrWhiteSpace(artifact.Accessibility.Description)) return artifact.Accessibility.Description!;
        if (!string.IsNullOrWhiteSpace(artifact.Accessibility.Name)) return artifact.Accessibility.Name!;
        if (!string.IsNullOrWhiteSpace(artifact.Title) && !string.IsNullOrWhiteSpace(artifact.Subtitle)) return artifact.Title + ". " + artifact.Subtitle;
        if (!string.IsNullOrWhiteSpace(artifact.Title)) return artifact.Title;
        return artifact.Id;
    }

    private static string ResolveAlternativeText(OfficeVisualSource source) {
        if (source.Decorative) return string.Empty;
        if (!string.IsNullOrWhiteSpace(source.AltText)) return source.AltText;
        if (!string.IsNullOrWhiteSpace(source.Title)) return source.Title;
        return source.Id;
    }

    private static bool HasLinkedRegions(VisualArtifact artifact) {
        for (int i = 0; i < artifact.Regions.Count; i++) {
            if (!string.IsNullOrWhiteSpace(artifact.Regions[i].Href)) return true;
        }
        return false;
    }

    private static IReadOnlyList<OfficeVisualRegion> ConvertRegions(
        VisualArtifact artifact,
        double sourceWidth,
        double sourceHeight,
        double targetWidth,
        double targetHeight) {
        var regions = new List<OfficeVisualRegion>(artifact.Regions.Count);
        double scaleX = targetWidth / sourceWidth;
        double scaleY = targetHeight / sourceHeight;
        for (int i = 0; i < artifact.Regions.Count; i++) {
            VisualArtifactRegion region = artifact.Regions[i];
            ChartRect? bounds = region.Bounds;
            regions.Add(new OfficeVisualRegion(
                region.Id,
                region.Kind,
                region.Label,
                region.AlternativeText,
                region.Href,
                bounds?.X * scaleX,
                bounds?.Y * scaleY,
                bounds?.Width * scaleX,
                bounds?.Height * scaleY,
                new Dictionary<string, string>(region.Metadata, StringComparer.Ordinal)));
        }
        return regions;
    }
}
