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
                var diagnostics = new List<OfficeDiagnostic>();
                const string source = "Drawing";
                // The same planner as encoded output applies RasterOverflowBehavior, so an oversized drawing is reduced or refused alike.
                var plan = OfficeRasterExportPlanner.Resolve(Width, Height, OfficeImageExportFormat.Png, effective, source);
                if (plan.Diagnostic != null) diagnostics.Add(plan.Diagnostic);
                var image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                    Scale = plan.Limit.Scale, Background = effective.BackgroundColor,
                    ImageCodec = new OfficeRasterImageFallbackCodec(effective.ImageCodec, diagnostics, source),
                    MaxRasterPixels = effective.MaxRasterPixels, TextShapingProvider = effective.TextShapingProvider,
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
    /// <remarks>
    /// SVG output reads <see cref="OfficeImageExportOptions.SvgSizeUnit"/> for the root size unit and
    /// <see cref="OfficeImageExportOptions.SvgResourceIdPrefix"/> for generated resource IDs; the UTF-8 markup is in
    /// <see cref="OfficeImageExportResult.Bytes"/>.
    /// </remarks>
    public OfficeImageExportResult ToImage(OfficeImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Image(options, "Drawing", () => ExportImage(options, cancellationToken));

    private static int SvgPixelDimension(double pixels, bool pointRoot) =>
        (int)Math.Max(1D, pointRoot ? Math.Min(int.MaxValue, Math.Round(pixels)) : OfficeRasterScaleLimiter.CeilingPixels(pixels));

    internal OfficeImageExportResult ExportImage(OfficeImageExportOptions? options, CancellationToken cancellationToken) {
        var effective = (options ?? new OfficeImageExportOptions()).CreateEffectiveImageExportOptions<OfficeImageExportOptions>();
        OfficeImageExportFormat format = effective.Format;
        return OfficeImageExportExecutionScope.Run(effective, cancellationToken, token => {
            token.ThrowIfCancellationRequested();
            var drawing = Clone().ApplyImageExportOptions(effective);
            var diagnostics = new List<OfficeDiagnostic>();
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
                double rootScale = effective.SvgSizeUnit == OfficeSvgSizeUnit.Point ? scale * 72D / 96D : scale;
                byte[] svg = OfficeDrawingSvgExporter.ToSvgBytes(drawing, rootScale, effective.SvgSizeUnit, codec,
                    resourceIdPrefix: effective.SvgResourceIdPrefix, maximumUtf8Bytes: effective.MaxOutputBytes, cancellationToken: token,
                    maximumRasterPixels: effective.MaxRasterPixels, diagnosticSink: diagnostics, diagnosticSource: source);
                // Report the size an SVG reader sees: pixel roots are whole pixels, point roots keep their exact
                // physical size, which a reader converts to the nearest CSS pixel.
                bool pointRoot = effective.SvgSizeUnit == OfficeSvgSizeUnit.Point;
                return effective.EnsureAccepted(new OfficeImageExportResult(format, SvgPixelDimension(Width * scale, pointRoot),
                    SvgPixelDimension(Height * scale, pointRoot), svg, source: source, diagnostics: diagnostics));
            }
            if (!format.IsRaster()) throw new ArgumentOutOfRangeException(nameof(options), "The selected image format is not supported.");
            var plan = OfficeRasterExportPlanner.Resolve(Width, Height, format, effective, source);
            if (plan.Diagnostic != null) diagnostics.Add(plan.Diagnostic);
            var image = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
                Scale = plan.Limit.Scale, Background = effective.BackgroundColor, ImageCodec = codec,
                MaxRasterPixels = effective.MaxRasterPixels, TextShapingProvider = effective.TextShapingProvider,
                TextShapingLanguage = effective.TextShapingLanguage, DiagnosticSink = diagnostics,
                DiagnosticSource = source, CancellationToken = token
            });
            byte[] bytes = OfficeRasterImageEncoder.Encode(image, format, plan.CreateEncodingOptions(), effective.MaxOutputBytes, token);
            token.ThrowIfCancellationRequested();
            return effective.EnsureAccepted(new OfficeImageExportResult(format, image.Width, image.Height, bytes, source: source, diagnostics: diagnostics));
        });
    }
}
