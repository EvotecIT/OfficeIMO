namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>Renders the drawing to RGBA pixels, one pixel per drawing unit at the default scale of 1.</summary>
    /// <remarks>Use <see cref="ToImage(OfficeImageExportFormat, OfficeImageExportOptions?, CancellationToken)"/> for encoded PNG, JPEG, TIFF, WebP or SVG output.</remarks>
    public OfficeRasterImage ToRasterImage(OfficeDrawingRasterRenderOptions? options = null) =>
        OfficeDrawingRasterRenderer.Render(this, options ?? new OfficeDrawingRasterRenderOptions());

    /// <summary>Exports a detached drawing through the shared density, encoding, font, diagnostic and safety contracts. Options define the drawing's logical units per inch.</summary>
    public OfficeImageExportResult ToImage(OfficeImageExportFormat format, OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = (options ?? new OfficeImageExportOptions()).CreateEffectiveImageExportOptions<OfficeImageExportOptions>();
        return OfficeImageExportExecutionScope.Run(effective, cancellationToken, token => {
            token.ThrowIfCancellationRequested();
            var drawing = Clone().ApplyImageExportOptions(effective);
            var diagnostics = new List<OfficeImageExportDiagnostic>();
            const string source = "Drawing";
            var codec = new OfficeRasterImageFallbackCodec(effective.ImageCodec, diagnostics, source);
            if (format == OfficeImageExportFormat.Svg) {
                if (effective.BackgroundColor.A > 0) {
                    var shape = OfficeShape.Rectangle(drawing.Width, drawing.Height);
                    shape.FillColor = effective.BackgroundColor;
                    shape.StrokeWidth = 0;
                    var background = new OfficeDrawingShape(shape, 0, 0);
                    drawing._shapes.Insert(0, background);
                    drawing._elements.Insert(0, background);
                }
                double scale = effective.GetEffectiveScale(Width, Height);
                byte[] svg = OfficeDrawingSvgExporter.ToSvgBytes(drawing, scale, OfficeSvgSizeUnit.Pixel, codec,
                    resourceIdPrefix: null, maximumUtf8Bytes: effective.MaximumTotalEncodedBytes, cancellationToken: token,
                    maximumRasterPixels: effective.MaximumRasterPixels, diagnosticSink: diagnostics, diagnosticSource: source);
                return effective.EnsureAccepted(new OfficeImageExportResult(format, (int)Math.Max(1D, OfficeRasterScaleLimiter.CeilingPixels(Width * scale)),
                    (int)Math.Max(1D, OfficeRasterScaleLimiter.CeilingPixels(Height * scale)), svg, source: source, diagnostics: diagnostics));
            }
            if (!format.IsRaster()) throw new ArgumentOutOfRangeException(nameof(format));
            var plan = OfficeRasterExportPlanner.Resolve(Width, Height, format, effective, source);
            if (plan.Diagnostic != null) diagnostics.Add(plan.Diagnostic);
            var image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                Scale = plan.Limit.Scale, Background = effective.BackgroundColor, ImageCodec = codec,
                MaximumRasterPixels = effective.MaximumRasterPixels, TextShapingProvider = effective.TextShapingProvider,
                TextShapingLanguage = effective.TextShapingLanguage, DiagnosticSink = diagnostics,
                DiagnosticSource = source, CancellationToken = token
            });
            byte[] bytes = OfficeRasterImageEncoder.Encode(image, format, plan.CreateEncodingOptions(), effective.MaximumTotalEncodedBytes, token);
            token.ThrowIfCancellationRequested();
            return effective.EnsureAccepted(new OfficeImageExportResult(format, image.Width, image.Height, bytes, source: source, diagnostics: diagnostics));
        });
    }
}
