using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal static class VisioImageExportEngine {
    private const double DefaultPixelsPerInch = 96D;
    private const long MaximumSupersampledPixels = 32_000_000L;

    internal static OfficeImageExportResult Render(
        VisioPage page,
        OfficeImageExportFormat format,
        VisioImageExportOptions options,
        string? name = null,
        string? source = null,
        CancellationToken cancellationToken = default,
        OfficeImageExportEncodingBudget? encodingBudget = null) {
        ArgumentNullException.ThrowIfNull(page);
        ArgumentNullException.ThrowIfNull(options);
        // Callers pass a private, validated snapshot. Batch pages share it across threads, so it is never validated (and resolved) again here.
        return OfficeImageExportExecutionScope.Run(
            options,
            cancellationToken,
            token => RenderCore(page, format, options, name, source, token, encodingBudget));
    }

    private static OfficeImageExportResult RenderCore(
        VisioPage page,
        OfficeImageExportFormat format,
        VisioImageExportOptions options,
        string? name,
        string? source,
        CancellationToken cancellationToken,
        OfficeImageExportEncodingBudget? encodingBudget) {
        cancellationToken.ThrowIfCancellationRequested();

        VisioRenderProjection projection = VisioRenderProjection.Create(page);
        double logicalWidth = projection.WidthInches * DefaultPixelsPerInch;
        double logicalHeight = projection.HeightInches * DefaultPixelsPerInch;
        double pixelsPerInch = ResolvePixelsPerInch(options.GetEffectiveScale(logicalWidth, logicalHeight));
        string resultName = string.IsNullOrWhiteSpace(name) ? page.Name : name!;
        string resultSource = string.IsNullOrWhiteSpace(source) ? "Visio page" : source!;
        var diagnostics = new List<OfficeImageExportDiagnostic>();
        var layerVisibility = new VisioRenderLayerVisibility(page, options.LayerMode);
        if (format == OfficeImageExportFormat.Svg || string.IsNullOrWhiteSpace(options.FontFilePath)) {
            VisioImageExportFontDiagnostics.Append(page, options.Fonts, diagnostics, resultSource,
                options.RenderText, options.RenderConnectorLabels, layerVisibility, cancellationToken);
        }
        if (format == OfficeImageExportFormat.Svg) {
            int width = Scaled(projection.WidthInches, pixelsPerInch);
            int height = Scaled(projection.HeightInches, pixelsPerInch);
            byte[] bytes = encodingBudget == null
                ? EncodeSvgWithinLimit(
                    VisioSvgRenderer.Render(
                        page,
                        CreateSvgOptions(options, pixelsPerInch, diagnostics, resultSource, cancellationToken), layerVisibility),
                    options.MaximumTotalEncodedBytes)
                : encodingBudget.EncodeWithinRemainingBudget(
                    remaining => EncodeSvgWithinLimit(
                        VisioSvgRenderer.Render(
                            page,
                            CreateSvgOptions(options, pixelsPerInch, diagnostics, resultSource, cancellationToken), layerVisibility),
                        remaining),
                    cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return options.EnsureAccepted(new OfficeImageExportResult(
                format,
                width,
                height,
                bytes,
                resultName,
                resultSource,
                diagnostics));
        }

        if (!format.IsRaster()) {
            throw new ArgumentOutOfRangeException(nameof(format), format, "Unsupported image export format.");
        }

        long workingPixelLimit = Math.Max(1L, MaximumSupersampledPixels / ((long)options.Supersampling * options.Supersampling));
        OfficeRasterExportPlan plan = OfficeRasterExportPlanner.Resolve(
            logicalWidth,
            logicalHeight,
            format,
            options,
            workingPixelLimit,
            resultSource);
        if (plan.Diagnostic != null) diagnostics.Add(plan.Diagnostic);

        double effectivePixelsPerInch = ResolvePixelsPerInch(plan.Limit.Scale);
        OfficeRasterImage image = VisioPngRenderer.RenderRaster(
            page,
            CreatePngOptions(options, effectivePixelsPerInch, diagnostics, resultSource, cancellationToken), layerVisibility);
        byte[] encoded = encodingBudget == null
            ? OfficeRasterImageEncoder.Encode(
                image,
                format,
                plan.CreateEncodingOptions(),
                options.MaximumTotalEncodedBytes,
                cancellationToken)
            : OfficeRasterImageEncoder.Encode(
                image,
                format,
                plan.CreateEncodingOptions(),
                encodingBudget,
                cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return options.EnsureAccepted(new OfficeImageExportResult(
            format,
            image.Width,
            image.Height,
            encoded,
            resultName,
            resultSource,
            diagnostics));
    }

    private static byte[] EncodeSvgWithinLimit(string svg, long maximumBytes) {
        long byteCount = Encoding.UTF8.GetByteCount(svg);
        if (byteCount > maximumBytes) {
            throw new OfficeImageExportBatchLimitException(
                nameof(OfficeImageExportOptions.MaximumTotalEncodedBytes),
                byteCount,
                maximumBytes);
        }
        return Encoding.UTF8.GetBytes(svg);
    }

    private static VisioPngSaveOptions CreatePngOptions(
        VisioImageExportOptions options,
        double pixelsPerInch,
        ICollection<OfficeImageExportDiagnostic> diagnostics,
        string source,
        CancellationToken cancellationToken) =>
        new VisioPngSaveOptions {
            PixelsPerInch = pixelsPerInch,
            BackgroundColor = options.BackgroundColor,
            RenderText = options.RenderText,
            LayerMode = options.LayerMode,
            FontFilePath = options.FontFilePath,
            FontFaceName = options.FontFaceName,
            FontCollectionIndex = options.FontCollectionIndex,
            Fonts = options.Fonts.Clone(),
            TextShapingProvider = options.TextShapingProvider,
            TextShapingLanguage = options.TextShapingLanguage,
            CancellationToken = cancellationToken,
            RenderStencilArtwork = options.RenderStencilArtwork,
            RenderConnectorLabels = options.RenderConnectorLabels,
            ResolveConnectorLabelOverlaps = options.ResolveConnectorLabelOverlaps,
            Supersampling = options.Supersampling,
            ImageCodec = options.ImageCodec,
            ImageDiagnostics = diagnostics,
            ImageDiagnosticSource = source
        };

    private static VisioSvgSaveOptions CreateSvgOptions(
        VisioImageExportOptions options,
        double pixelsPerInch,
        ICollection<OfficeImageExportDiagnostic> diagnostics,
        string source,
        CancellationToken cancellationToken) =>
        new VisioSvgSaveOptions {
            PixelsPerInch = pixelsPerInch,
            BackgroundColor = options.BackgroundColor,
            RenderText = options.RenderText,
            LayerMode = options.LayerMode,
            Fonts = options.Fonts.Clone(),
            RenderStencilArtwork = options.RenderStencilArtwork,
            RenderConnectorLabels = options.RenderConnectorLabels,
            ResolveConnectorLabelOverlaps = options.ResolveConnectorLabelOverlaps,
            IncludeXmlDeclaration = options.IncludeSvgXmlDeclaration,
            ImageCodec = options.ImageCodec,
            ImageDiagnostics = diagnostics,
            ImageDiagnosticSource = source,
            CancellationToken = cancellationToken
        };

    private static int Scaled(double inches, double pixelsPerInch) {
        double value = Math.Ceiling(Math.Max(inches, 0.01D) * pixelsPerInch);
        if (double.IsNaN(value) || double.IsInfinity(value) || value > int.MaxValue) {
            throw new ArgumentOutOfRangeException(nameof(pixelsPerInch), "The requested SVG dimensions exceed supported integer bounds.");
        }
        return Math.Max(1, (int)value);
    }

    private static double ResolvePixelsPerInch(double scale) {
        double pixelsPerInch = DefaultPixelsPerInch * scale;
        if (double.IsNaN(pixelsPerInch) || double.IsInfinity(pixelsPerInch) || pixelsPerInch <= 0D) {
            throw new ArgumentOutOfRangeException(nameof(scale), "The requested scale exceeds supported Visio image dimensions.");
        }
        return pixelsPerInch;
    }
}
