using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>Renders the drawing to RGBA pixels, one pixel per drawing unit at the default scale of 1.</summary>
    /// <remarks>
    /// Reads the scale, output size limits, background, image codec, fonts and text shaping from <paramref name="options"/>.
    /// Applies the render timeout, the diagnostic policy and the loss policy like encoded output: under
    /// <see cref="OfficeLossPolicy.Fail"/> a reduced scale or an image that cannot be decoded throws.
    /// Use <see cref="ToImage(OfficeImageExportOptions?, CancellationToken)"/> for encoded PNG, JPEG, TIFF, WebP or SVG output.
    /// </remarks>
    public OfficeRasterImage ToRasterImage(OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        var effective = (options ?? new OfficeImageExportOptions()).CreateEffectiveImageExportOptions<OfficeImageExportOptions>();
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            OfficeConversionReport completed = null!;
            OfficeRasterImage raster = OfficeImageExportExecutionScope.Run(effective, cancellationToken, token => {
                token.ThrowIfCancellationRequested();
                var drawing = Clone().ApplyImageExportOptions(effective);
                var diagnostics = new List<OfficeImageExportDiagnostic>();
                const string source = "Drawing";
                // The same planner as encoded output applies RasterOverflowBehavior, so an oversized drawing is reduced or refused alike.
                var plan = OfficeRasterExportPlanner.Resolve(Width, Height, OfficeImageExportFormat.Png, effective, source);
                if (plan.Diagnostic != null) diagnostics.Add(plan.Diagnostic);
                var image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                    Scale = plan.Limit.Scale, Background = effective.BackgroundColor,
                    ImageCodec = new OfficeRasterImageFallbackCodec(effective.ImageCodec, diagnostics, source),
                    MaximumRasterPixels = effective.MaxRasterPixels, TextShapingProvider = effective.TextShapingProvider,
                    TextShapingLanguage = effective.TextShapingLanguage, DiagnosticSink = diagnostics,
                    DiagnosticSource = source, CancellationToken = token
                });
                token.ThrowIfCancellationRequested();
                effective.EnsureAccepted(source, diagnostics);
                completed = OfficeImageExportEvidence.CreateReport(source, OfficeImageExportFormat.Png, diagnostics, 1);
                return image;
            });
            report = completed;
            return raster;
        });
    }

    /// <summary>Exports a detached drawing in <see cref="OfficeImageExportOptions.Format"/> through the shared density, encoding, font, diagnostic and safety contracts.</summary>
    public OfficeImageExportResult ToImage(OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Image(options, "Drawing", () => ToImage(options, OfficeSvgSizeUnit.Pixel, svgResourceIdPrefix: null, cancellationToken));

    /// <summary>
    /// Exports the drawing with format-owned SVG root settings: <paramref name="svgSizeUnit"/> writes the root size in pixels or
    /// in points at the same physical size, and <paramref name="svgResourceIdPrefix"/> prefixes generated resource IDs.
    /// </summary>
    internal OfficeImageExportResult ToImage(OfficeImageExportOptions? options, OfficeSvgSizeUnit svgSizeUnit, string? svgResourceIdPrefix,
        CancellationToken cancellationToken) {
        var effective = (options ?? new OfficeImageExportOptions()).CreateEffectiveImageExportOptions<OfficeImageExportOptions>();
        OfficeImageExportFormat format = effective.Format;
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
                // Point-sized roots keep the physical size of the pixel output: 96 pixels are 72 points.
                double rootScale = svgSizeUnit == OfficeSvgSizeUnit.Point ? scale * 72D / 96D : scale;
                byte[] svg = OfficeDrawingSvgExporter.ToSvgBytes(drawing, rootScale, svgSizeUnit, codec,
                    resourceIdPrefix: svgResourceIdPrefix, maximumUtf8Bytes: effective.MaxOutputBytes, cancellationToken: token,
                    maximumRasterPixels: effective.MaxRasterPixels, diagnosticSink: diagnostics, diagnosticSource: source);
                return effective.EnsureAccepted(new OfficeImageExportResult(format, (int)Math.Max(1D, OfficeRasterScaleLimiter.CeilingPixels(Width * scale)),
                    (int)Math.Max(1D, OfficeRasterScaleLimiter.CeilingPixels(Height * scale)), svg, source: source, diagnostics: diagnostics));
            }
            if (!format.IsRaster()) throw new ArgumentOutOfRangeException(nameof(options), "The selected image format is not supported.");
            var plan = OfficeRasterExportPlanner.Resolve(Width, Height, format, effective, source);
            if (plan.Diagnostic != null) diagnostics.Add(plan.Diagnostic);
            var image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                Scale = plan.Limit.Scale, Background = effective.BackgroundColor, ImageCodec = codec,
                MaximumRasterPixels = effective.MaxRasterPixels, TextShapingProvider = effective.TextShapingProvider,
                TextShapingLanguage = effective.TextShapingLanguage, DiagnosticSink = diagnostics,
                DiagnosticSource = source, CancellationToken = token
            });
            byte[] bytes = OfficeRasterImageEncoder.Encode(image, format, plan.CreateEncodingOptions(), effective.MaxOutputBytes, token);
            token.ThrowIfCancellationRequested();
            return effective.EnsureAccepted(new OfficeImageExportResult(format, image.Width, image.Height, bytes, source: source, diagnostics: diagnostics));
        });
    }
}
