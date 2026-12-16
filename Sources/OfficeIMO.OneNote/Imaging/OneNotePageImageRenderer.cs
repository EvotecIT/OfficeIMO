using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

internal static class OneNotePageImageRenderer {
    internal static OfficeImageExportResult Render(
        OneNotePage page,
        OneNotePageRenderingOptions effective,
        string? name = null,
        string? source = null,
        CancellationToken cancellationToken = default,
        OfficeImageExportEncodingBudget? encodingBudget = null) {
        ArgumentNullException.ThrowIfNull(page);
        ArgumentNullException.ThrowIfNull(effective);
        return OfficeImageExportExecutionScope.Run(
            effective,
            cancellationToken,
            token => RenderCore(page, effective, name, source, token, encodingBudget));
    }

    private static OfficeImageExportResult RenderCore(
        OneNotePage page,
        OneNotePageRenderingOptions effective,
        string? name,
        string? source,
        CancellationToken cancellationToken,
        OfficeImageExportEncodingBudget? encodingBudget) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeImageExportFormat format = effective.Format;
        OneNotePageVisualSnapshot snapshot = OneNotePageRenderer.CreateSnapshot(page, effective);
        cancellationToken.ThrowIfCancellationRequested();
        if (format == OfficeImageExportFormat.Svg) {
            var diagnostics = new List<OfficeDiagnostic>(snapshot.Diagnostics);
            var fallbackCodec = new OfficeRasterImageFallbackCodec(effective.ImageCodec, diagnostics, source ?? "OneNote page");
            double scale = effective.GetEffectiveScale(snapshot.Drawing.Width, snapshot.Drawing.Height);
            byte[] bytes = encodingBudget == null
                ? OfficeDrawingSvgExporter.ToSvgBytes(
                    snapshot.Drawing,
                    effective.GetSvgRootScale(scale),
                    effective.SvgSizeUnit,
                    fallbackCodec,
                    resourceIdPrefix: effective.SvgResourceIdPrefix,
                    maximumUtf8Bytes: effective.MaxOutputBytes,
                    cancellationToken)
                : encodingBudget.EncodeWithinRemainingBudget(
                    remaining => OfficeDrawingSvgExporter.ToSvgBytes(
                        snapshot.Drawing,
                        effective.GetSvgRootScale(scale),
                        effective.SvgSizeUnit,
                        fallbackCodec,
                        resourceIdPrefix: effective.SvgResourceIdPrefix,
                        maximumUtf8Bytes: remaining,
                        cancellationToken),
                    cancellationToken);
            return effective.EnsureAccepted(new OfficeImageExportResult(
                format,
                effective.GetSvgReportedDimension(snapshot.Drawing.Width * scale),
                effective.GetSvgReportedDimension(snapshot.Drawing.Height * scale),
                bytes,
                name ?? page.Title,
                source ?? "OneNote page",
                diagnostics));
        }
        if (format == OfficeImageExportFormat.Png || format == OfficeImageExportFormat.Jpeg ||
            format == OfficeImageExportFormat.Tiff || format == OfficeImageExportFormat.Webp) {
            var diagnostics = new List<OfficeDiagnostic>(snapshot.Diagnostics);
            OfficeRasterExportPlan plan = OfficeRasterExportPlanner.Resolve(
                snapshot.Drawing.Width,
                snapshot.Drawing.Height,
                format,
                effective,
                source ?? "OneNote page");
            if (plan.Diagnostic != null) diagnostics.Add(plan.Diagnostic);
            var fallbackCodec = new OfficeRasterImageFallbackCodec(effective.ImageCodec, diagnostics, source ?? "OneNote page");
            OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(snapshot.Drawing, new OfficeDrawingRasterRenderOptions {
                Scale = plan.Limit.Scale,
                Background = effective.BackgroundColor,
                ImageCodec = fallbackCodec,
                TextShapingProvider = effective.TextShapingProvider,
                TextShapingLanguage = effective.TextShapingLanguage,
                DiagnosticSink = diagnostics,
                DiagnosticSource = source ?? "OneNote page",
                CancellationToken = cancellationToken
            });
            byte[] bytes = encodingBudget == null
                ? OfficeRasterImageEncoder.Encode(
                    raster,
                    format,
                    plan.CreateEncodingOptions(),
                    effective.MaxOutputBytes,
                    cancellationToken)
                : OfficeRasterImageEncoder.Encode(
                    raster,
                    format,
                    plan.CreateEncodingOptions(),
                    encodingBudget,
                    cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            return effective.EnsureAccepted(new OfficeImageExportResult(
                format,
                raster.Width,
                raster.Height,
                bytes,
                name ?? page.Title,
                source ?? "OneNote page",
                diagnostics));
        }
        throw new ArgumentOutOfRangeException(nameof(effective), "Unsupported image format.");
    }

    internal static OfficeRasterScaleLimit ResolveRasterScaleLimit(
        double width,
        double height,
        OfficeImageExportFormat format,
        OneNotePageRenderingOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        OneNotePageRenderingOptions effective = options.CreateEffectiveImageExportOptions<OneNotePageRenderingOptions>();
        return OfficeRasterExportPlanner.Resolve(width, height, format, effective).Limit;
    }

}
