using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    /// <summary>
    /// Draws a horizontal rule as a single line that author borders or a background replace, and centers a rule
    /// that is narrower than its container unless its margins or align attribute say otherwise.
    /// </summary>
    private static void ApplyRuleDefaults(IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        bool filled = style.BackgroundColor is { A: > 0 } || style.HasDeclaredBackgroundImage;
        double lineWidth = HtmlLegacyAttributes.TryPixels(element.GetAttribute("size"), out double size)
            ? Math.Max(1D, Math.Min(size, 100D)) : filled ? 0D : 1D;
        OfficeColor lineColor = HasAuthoredValue(computed, "color") ? style.Color
            : HtmlLegacyAttributes.TryColor(element.GetAttribute("color"), out OfficeColor legacy) ? legacy
            : OfficeColor.Black;
        style.Borders = new HtmlRenderBorderEdges(
            ResolveDefaultBorderSide(computed, "border-top", style.Borders.Top, lineWidth, lineColor),
            ResolveDefaultBorderSide(computed, "border-right", style.Borders.Right, 0D, lineColor),
            ResolveDefaultBorderSide(computed, "border-bottom", style.Borders.Bottom, 0D, lineColor),
            ResolveDefaultBorderSide(computed, "border-left", style.Borders.Left, 0D, lineColor));
        style.BorderDeclared = true;

        if (!HasAuthoredValue(computed, "width") && !HasAuthoredValue(computed, "max-width") && !element.HasAttribute("width")) return;
        string? align = element.GetAttribute("align")?.Trim().ToLowerInvariant();
        if (align != "left" && !HasAuthoredValue(computed, "margin-left")) style.MarginLeftAuto = true;
        if (align != "right" && !HasAuthoredValue(computed, "margin-right")) style.MarginRightAuto = true;
    }

    // The space after a document table separates it from the text that follows. Email and layout tables
    // nest several levels deep, where repeating it would push the content of every cell apart.
    private static bool IsInsideTableCell(IElement element) {
        for (IElement? ancestor = element.ParentElement; ancestor != null; ancestor = ancestor.ParentElement) {
            if (IsTableCellElement(ancestor)) return true;
        }
        return false;
    }
}
