using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Represents a locally positioned box's pure translation as its paged placement.
    /// Its containing block still owns flow height; viewport-fixed and normal-flow paint
    /// effects retain their separate transform/fragmentation behavior.
    /// </summary>
    private void TryTakePositionedTranslation(
        ref HtmlRenderFlowBlock block,
        HtmlRenderBoxStyle style,
        double containingWidth,
        out double offsetX,
        out double offsetY) {
        offsetX = 0D;
        offsetY = 0D;
        // An unpainted wrapper can expose its child's sole effect group. Require
        // a successfully resolved transform on the positioned box itself;
        // unsupported transforms also leave descendant paint effects untouched.
        if (style.UsedTransform == "none") return;
        if (block.Visuals.Count != 1 || block.Visuals[0] is not HtmlRenderEffectGroup effect) return;
        OfficeTransform transform = effect.Transform;
        if (transform.M11 != 1D || transform.M22 != 1D || transform.M12 != 0D || transform.M21 != 0D) return;
        double boxWidth = ResolveBoxWidth(Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight), style);
        double boxHeight = Math.Max(0.01D, block.Height - style.MarginTop - style.MarginBottom);
        if (!HtmlCssTransformParser.TryParse(
                style.UsedTransform, style.TransformOrigin, style.MarginLeft, style.MarginTop,
                boxWidth, boxHeight, style.Font.Size, _options.DefaultFontSize,
                CssViewportWidth, CssViewportHeight,
                style.ContainerUnitWidth ?? double.NaN, style.ContainerUnitHeight ?? double.NaN,
                out OfficeTransform ownedTransform, out _)
            || !transform.Equals(ownedTransform)) return;
        offsetX = transform.OffsetX;
        offsetY = transform.OffsetY;
        block = block.WithVisuals(new[] {
            new HtmlRenderEffectGroup(
                effect.X, effect.Y, effect.Width, effect.Height,
                OfficeTransform.Identity, effect.Opacity, effect.Visuals,
                effect.PaintOrder, effect.Source, effect.LayoutY, effect.Effects)
        });
    }
}
