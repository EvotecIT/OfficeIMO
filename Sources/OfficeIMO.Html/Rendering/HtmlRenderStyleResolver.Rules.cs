using System.Globalization;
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
        double lineWidth = int.TryParse(element.GetAttribute("size"), NumberStyles.None, CultureInfo.InvariantCulture, out int size)
            ? Math.Max(1, Math.Min(size, 100)) : filled ? 0D : 1D;
        OfficeColor lineColor = HasAuthoredValue(computed, "color") ? style.Color
            : OfficeColor.TryParse(element.GetAttribute("color") ?? string.Empty, OfficeColorSyntax.Css, out OfficeColor legacy) ? legacy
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

        // An authored line style replaces the default of its side; a width or color alone changes the default line.
        HtmlRenderBorderSide ResolveSide(string side, HtmlRenderBorderSide authored, double defaultWidth) {
            if (IsAuthored("border", string.Empty) || IsAuthored(side, string.Empty) || IsAuthored(side, "-style")) return authored;
            double width = IsAuthored(side, "-width") ? authored.Width : defaultWidth;
            OfficeColor color = IsAuthored(side, "-color") ? authored.Color : lineColor;
            return width > 0D ? new HtmlRenderBorderSide(width, "solid", color) : new HtmlRenderBorderSide(0D, "none", color);
        }

        bool IsAuthored(string side, string component) => HasAuthoredValue(computed, side + component)
            || component.Length > 0 && HasAuthoredValue(computed, "border" + component);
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
