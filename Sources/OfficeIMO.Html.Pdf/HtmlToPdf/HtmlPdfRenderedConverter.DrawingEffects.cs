using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    private static bool TryAddRasterizedDrawingEffect(
        PdfCore.PdfPageCanvas canvas,
        HtmlRenderDrawing visual,
        OfficeDrawing source,
        double rasterScale,
        PdfImageResourceCache imageResources,
        PdfCore.PdfConversionReport conversionReport,
        CancellationToken cancellationToken,
        bool suppressLink) {
        if (!TryGetRasterizedDrawingEffectReason(source, out string effectReason)) return false;

        var imageDiagnostics = new List<OfficeDiagnostic>();
        byte[] png = OfficeDrawingRasterRenderer.ToPng(source, new OfficeDrawingRasterRenderOptions {
            Scale = rasterScale,
            ImageCodec = imageResources.ImageCodec,
            MaxRasterPixels = imageResources.MaxPixels,
            Background = OfficeColor.Transparent,
            DiagnosticSink = imageDiagnostics,
            DiagnosticSource = visual.Source,
            CancellationToken = cancellationToken
        });
        foreach (var diagnostic in imageDiagnostics) {
            conversionReport.Add(new PdfCore.PdfConversionWarning(
                "OfficeIMO.Html.Pdf",
                diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageStaticFrameSelected
                    ? HtmlPdfDiagnosticCodes.ImageStaticFrameSelected
                    : diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeOmitted
                        ? HtmlPdfDiagnosticCodes.ImagePayloadOmitted : diagnostic.Code,
                diagnostic.Location ?? "html-drawing-image", diagnostic.Message,
                OfficeDiagnosticSeverity.Warning, diagnostic.LossKind));
        }
        PdfCore.PdfCanvasImageResource? effectImage = imageResources.GetOrCreate(png, "image/png");
        if (effectImage != null) {
            bool fragmentLink = !suppressLink && IsFragmentLink(visual.LinkUri);
            canvas.ImageShared(
                effectImage,
                visual.X * PointsPerCssPixel,
                visual.Y * PointsPerCssPixel,
                visual.Width * PointsPerCssPixel,
                visual.Height * PointsPerCssPixel,
                linkUri: suppressLink || fragmentLink ? null : visual.LinkUri,
                linkContents: suppressLink || visual.LinkUri == null || fragmentLink ? null : visual.Source,
                altText: string.IsNullOrWhiteSpace(visual.AltText) ? null : visual.AltText);
            if (fragmentLink) {
                canvas.LinkToNamedDestination(
                    MapNamedDestination(visual.LinkUri!.Substring(1)),
                    global::OfficeIMO.OfficeLength.Points(visual.X * PointsPerCssPixel),
                    global::OfficeIMO.OfficeLength.Points(visual.Y * PointsPerCssPixel),
                    global::OfficeIMO.OfficeLength.Points(visual.Width * PointsPerCssPixel),
                    global::OfficeIMO.OfficeLength.Points(visual.Height * PointsPerCssPixel),
                    visual.Source);
            }
        }
        conversionReport.Add(new PdfCore.PdfConversionWarning(
            "OfficeIMO.Html.Pdf",
            "HtmlPdfDrawingEffectRasterized",
            visual.Source ?? "html-drawing",
            "A managed drawing with " + effectReason + " was rasterized to preserve its compositing semantics in PDF output.",
            OfficeDiagnosticSeverity.Warning,
            details: new Dictionary<string, string> {
                ["Effect"] = effectReason,
                ["Representation"] = "managed-png"
            }));
        return true;
    }

    private static bool ContainsBlendMode(OfficeDrawing drawing) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingEffectGroup effectGroup) {
                if (effectGroup.BlendMode != OfficeBlendMode.Normal || ContainsBlendMode(effectGroup.InnerDrawing)) return true;
                if (effectGroup.SoftMask is OfficeDrawingSoftMask mask && ContainsBlendMode(mask.Drawing)) return true;
            } else if (element is OfficeDrawingGroup drawingGroup) {
                if (ContainsBlendMode(drawingGroup.InnerDrawing)) return true;
            } else if (element is OfficeDrawingTilingPattern tilingPattern && ContainsBlendMode(tilingPattern.InnerTile)) {
                return true;
            }
        }
        return false;
    }

    private static bool TryGetRasterizedDrawingEffectReason(OfficeDrawing drawing, out string reason) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingEffectGroup effectGroup) {
                if (effectGroup.SoftMask is OfficeDrawingSoftMask mask) {
                    if (mask.Mode != OfficeSoftMaskMode.Luminosity ||
                        mask.LuminosityStandard != OfficeSoftMaskLuminosityStandard.PdfDeviceRgb ||
                        mask.BackdropColor.A != 0) {
                        reason = "a vector soft mask";
                        return true;
                    }
                    if (TryGetRasterizedDrawingEffectReason(mask.Drawing, out reason)) return true;
                }
                // Blend modes stay native: the PDF effect group's /BM composites with the page underneath.
                if (TryGetRasterizedDrawingEffectReason(effectGroup.InnerDrawing, out reason)) return true;
            } else if (element is OfficeDrawingGroup drawingGroup) {
                if (TryGetRasterizedDrawingEffectReason(drawingGroup.InnerDrawing, out reason)) return true;
            } else if (element is OfficeDrawingTilingPattern tilingPattern
                       && TryGetRasterizedDrawingEffectReason(tilingPattern.InnerTile, out reason)) {
                return true;
            }
        }

        reason = string.Empty;
        return false;
    }
}
