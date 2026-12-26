using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        private bool _suppressDrawingLinks;
        private bool _drawingIsOpacityData;

        private void DrawDrawingEffectAt(OfficeDrawingEffectGroup effect, double originX, double originTopY, DrawingTextMetricsState metrics) {
            OfficeTransform transform = ToTopLeftPageTransform(effect.Transform, originX, originTopY);
            PageEffectGroup? maskGroup = null;
            if (effect.SoftMask != null) {
                OfficeDrawingSoftMask mask = effect.SoftMask;
                if (mask.BackdropColor.A != 0) {
                    throw new NotSupportedException("PDF drawing masks require a transparent backdrop.");
                }
                if (mask.Mode == OfficeSoftMaskMode.Luminosity &&
                    !mask.MatchesPdfLuminosity()) {
                    throw new NotSupportedException("PDF luminosity drawing masks require the PdfDeviceRgb luminosity standard.");
                }
                maskGroup = RenderMaskGroup(ConvertTopLeftCanvasTransform(transform, currentOpts.PageHeight.ToPoints()), mask.Mode == OfficeSoftMaskMode.Luminosity,
                    () => RenderEffectGroup(ToTopLeftPageTransform(mask.Transform, originX, originTopY), 1D,
                        () => DrawDrawingElements(mask.InnerDrawing, originX, originTopY, metrics)));
            }
            Action renderContent = () => DrawDrawingElements(effect.InnerDrawing, originX, originTopY, metrics);
            if (maskGroup == null) RenderEffectGroup(transform, effect.Opacity, effect.BlendMode, renderContent);
            else RenderMaskedGroup(maskGroup, effect.SoftMask!.Mode, transform, effect.Opacity, effect.BlendMode, renderContent);
        }
    }
}
