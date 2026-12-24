using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    /// <summary>
    /// Draws a horizontal rule as a single line that author borders or a background replace, and centers a rule
    /// that is narrower than its container unless its margins or align attribute say otherwise.
    /// </summary>
    private static void ApplyRuleDefaults(IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        // A background only takes the place of the line when the rule has a height to show it and the line has no color of its own.
        bool filled = (style.ExplicitHeight > 0D || style.MinHeight > 0D) && (style.BackgroundColor is { A: > 0 } || style.HasDeclaredBackgroundImage)
            && !HasAuthoredValue(computed, "border-top-color") && !HasAuthoredValue(computed, "border-color");
        double lineWidth = HtmlLegacyAttributes.TryPixels(element.GetAttribute("size"), out double size)
            ? Math.Max(1D, Math.Min(size, 100D)) : filled ? 0D : 1D;
        OfficeColor lineColor = HasAuthoredValue(computed, "color") ? style.Color
            : HtmlLegacyAttributes.TryColor(element.GetAttribute("color"), out OfficeColor legacy) ? legacy
            : OfficeColor.Black;
        style.Borders = new HtmlRenderBorderEdges(
            ResolveSide("border-top", style.Borders.Top, lineWidth),
            ResolveSide("border-right", style.Borders.Right, 0D),
            ResolveSide("border-bottom", style.Borders.Bottom, 0D),
            ResolveSide("border-left", style.Borders.Left, 0D));
        style.BorderDeclared = true;

        if (!HasAuthoredValue(computed, "width") && !HasAuthoredValue(computed, "max-width") && !element.HasAttribute("width")) return;
        string? align = element.GetAttribute("align")?.Trim().ToLowerInvariant();
        if (align != "left" && !HasAuthoredValue(computed, "margin-left")) style.MarginLeftAuto = true;
        if (align != "right" && !HasAuthoredValue(computed, "margin-right")) style.MarginRightAuto = true;

        // A side with an authored line style is as wide as the line that browsers draw around a rule.
        HtmlRenderBorderSide ResolveSide(string side, HtmlRenderBorderSide authored, double defaultWidth) =>
            ResolveDefaultBorderSide(computed, side, authored,
                HasAuthoredValue(computed, side + "-style") || HasAuthoredValue(computed, "border-style") ? Math.Max(1D, defaultWidth) : defaultWidth, lineColor);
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
