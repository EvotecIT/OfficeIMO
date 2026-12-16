using OfficeIMO.Drawing;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Pdf.ChartForgeX;

internal static class OfficeVisualPdfDrawingResolver {
    public static OfficeDrawing Resolve(OfficeVisualConversionResult conversion) {
        if (!RequiresRasterFallback(conversion.Drawing)) return conversion.Drawing;
        if (conversion.LossPolicy == OfficeLossPolicy.Fail) {
            throw new OfficeConversionException("The converted visual uses a blend mode or soft mask that OfficeIMO.Pdf cannot keep as vector content.",
                conversion.Report.With(OfficeDiagnosticCodes.SvgFeaturesRasterized,
                    "The visual uses a blend mode or soft mask that PDF drawing cannot keep; it would be placed as a PNG.",
                    OfficeConversionLossKind.Approximation));
        }

        byte[] png = OfficeDrawingRasterRenderer.ToPng(conversion.Drawing, scale: 96D / 72D);
        var drawing = new OfficeDrawing(conversion.WidthPoints, conversion.HeightPoints);
        drawing.AddImage(
            png,
            "image/png",
            new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, conversion.WidthPoints, conversion.HeightPoints)),
            new OfficeDrawingImageOptions { AltText = conversion.AltText });
        return drawing;
    }

    private static bool RequiresRasterFallback(OfficeDrawing drawing) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingEffectGroup effectGroup) {
                if (effectGroup.BlendMode != OfficeBlendMode.Normal || effectGroup.SoftMask != null) return true;
                if (RequiresRasterFallback(effectGroup.Drawing)) return true;
            } else if (element is OfficeDrawingGroup group && RequiresRasterFallback(group.Drawing)) {
                return true;
            }
        }

        return false;
    }
}
