using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal static class VisioImageExportEngine {
    private const double DefaultPixelsPerInch = 96D;
    private const long MaximumSupersampledPixels = 32_000_000L;

    /// <summary>
    /// Renders one page with a validated snapshot. The calling operation owns the snapshot, the deadline and the acceptance
    /// policy; batch workers share the snapshot read-only.
    /// </summary>
    internal static OfficeImageExportResult Render(
        VisioPage page,
        VisioImageExportOptions options,
        string? name,
        string? source,
        CancellationToken cancellationToken,
        OfficeImageExportEncodingBudget? encodingBudget = null) {
        ArgumentNullException.ThrowIfNull(page);
        ArgumentNullException.ThrowIfNull(options);
        cancellationToken.ThrowIfCancellationRequested();

        OfficeImageExportFormat format = options.Format;
        bool shapeText = (options.Content & VisioImageContent.ShapeText) != 0;
        bool connectorLabels = (options.Content & VisioImageContent.ConnectorLabels) != 0;
        VisioRenderProjection projection = VisioRenderProjection.Create(page);
        double logicalWidth = projection.WidthInches * DefaultPixelsPerInch;
        double logicalHeight = projection.HeightInches * DefaultPixelsPerInch;
        double pixelsPerInch = ResolvePixelsPerInch(options.GetEffectiveScale(logicalWidth, logicalHeight));
        string resultName = string.IsNullOrWhiteSpace(name) ? page.Name : name!;
        string resultSource = string.IsNullOrWhiteSpace(source) ? "Visio page" : source!;
        var diagnostics = new List<OfficeDiagnostic>();
        var layerVisibility = new VisioRenderLayerVisibility(page, options.LayerMode);
        VisioImageExportFontDiagnostics.Append(page, options.Fonts, diagnostics, resultSource,
            shapeText, connectorLabels, layerVisibility, cancellationToken);
        if (format == OfficeImageExportFormat.Svg) {
            int width = Scaled(projection.WidthInches, pixelsPerInch);
            int height = Scaled(projection.HeightInches, pixelsPerInch);
            byte[] bytes = encodingBudget == null
                ? EncodeSvgWithinLimit(
                    VisioSvgRenderer.Render(
                        page,
                        CreateSvgSettings(options, pixelsPerInch, diagnostics, resultSource, cancellationToken), layerVisibility),
                    options.MaxOutputBytes)
                : encodingBudget.EncodeWithinRemainingBudget(
                    remaining => EncodeSvgWithinLimit(
                        VisioSvgRenderer.Render(
                            page,
                            CreateSvgSettings(options, pixelsPerInch, diagnostics, resultSource, cancellationToken), layerVisibility),
                        remaining),
                    cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return new OfficeImageExportResult(format, width, height, bytes, resultName, resultSource, diagnostics);
        }

        if (!format.IsRaster()) {
            throw new ArgumentOutOfRangeException(nameof(options), format, "Unsupported image export format.");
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
            CreateRasterSettings(options, effectivePixelsPerInch, diagnostics, resultSource, cancellationToken), layerVisibility);
        byte[] encoded = encodingBudget == null
            ? OfficeRasterImageEncoder.Encode(
                image,
                format,
                plan.CreateEncodingOptions(),
                options.MaxOutputBytes,
                cancellationToken)
            : OfficeRasterImageEncoder.Encode(
                image,
                format,
                plan.CreateEncodingOptions(),
                encodingBudget,
                cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return new OfficeImageExportResult(format, image.Width, image.Height, encoded, resultName, resultSource, diagnostics);
    }

    private static byte[] EncodeSvgWithinLimit(string svg, long maximumBytes) {
        long byteCount = Encoding.UTF8.GetByteCount(svg);
        if (byteCount > maximumBytes) {
            throw OfficeImageBatchLimit.Exceeded(
                nameof(OfficeImageExportOptions.MaxOutputBytes),
                byteCount,
                maximumBytes);
        }
        return Encoding.UTF8.GetBytes(svg);
    }

    private static VisioRasterRenderSettings CreateRasterSettings(
        VisioImageExportOptions options,
        double pixelsPerInch,
        ICollection<OfficeDiagnostic> diagnostics,
        string source,
        CancellationToken cancellationToken) =>
        new VisioRasterRenderSettings {
            PixelsPerInch = pixelsPerInch,
            BackgroundColor = options.BackgroundColor,
            RenderText = (options.Content & VisioImageContent.ShapeText) != 0,
            LayerMode = options.LayerMode,
            Fonts = options.Fonts.Clone(),
            TextShapingProvider = options.TextShapingProvider,
            TextShapingLanguage = options.TextShapingLanguage,
            CancellationToken = cancellationToken,
            RenderStencilArtwork = (options.Content & VisioImageContent.StencilArtwork) != 0,
            RenderConnectorLabels = (options.Content & VisioImageContent.ConnectorLabels) != 0,
            ResolveConnectorLabelOverlaps = options.ResolveConnectorLabelOverlaps,
            Supersampling = options.Supersampling,
            ImageCodec = options.ImageCodec,
            ImageDiagnostics = diagnostics,
            ImageDiagnosticSource = source
        };

    private static VisioSvgRenderSettings CreateSvgSettings(
        VisioImageExportOptions options,
        double pixelsPerInch,
        ICollection<OfficeDiagnostic> diagnostics,
        string source,
        CancellationToken cancellationToken) =>
        new VisioSvgRenderSettings {
            PixelsPerInch = pixelsPerInch,
            BackgroundColor = options.BackgroundColor,
            RenderText = (options.Content & VisioImageContent.ShapeText) != 0,
            LayerMode = options.LayerMode,
            Fonts = options.Fonts.Clone(),
            RenderStencilArtwork = (options.Content & VisioImageContent.StencilArtwork) != 0,
            RenderConnectorLabels = (options.Content & VisioImageContent.ConnectorLabels) != 0,
            ResolveConnectorLabelOverlaps = options.ResolveConnectorLabelOverlaps,
            IncludeXmlDeclaration = options.IncludeSvgXmlDeclaration,
            ResourceIdPrefix = options.SvgResourceIdPrefix,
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
