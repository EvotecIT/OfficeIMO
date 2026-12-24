using System.Globalization;
using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private static readonly string[] BorderStyleSources = {
        "border", "border-style", "border-top", "border-right", "border-bottom", "border-left",
        "border-top-style", "border-right-style", "border-bottom-style", "border-left-style"
    };

    /// <summary>
    /// Draws a horizontal rule as a single line that author borders or a background replace, and centers a rule
    /// that is narrower than its container unless its margins or align attribute say otherwise.
    /// </summary>
    private static void ApplyRuleDefaults(IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        if (!BorderStyleSources.Any(property => HasAuthoredValue(computed, property))) {
            bool filled = HasAuthoredValue(computed, "background") || HasAuthoredValue(computed, "background-color");
            double width = HasAuthoredValue(computed, "border-width") || HasAuthoredValue(computed, "border-top-width")
                ? style.Borders.Top.Width
                : int.TryParse(element.GetAttribute("size"), NumberStyles.None, CultureInfo.InvariantCulture, out int size)
                    ? Math.Max(1, Math.Min(size, 100))
                : filled ? 0D : 1D;
            OfficeColor color = HasAuthoredValue(computed, "border-color") || HasAuthoredValue(computed, "border-top-color")
                ? style.Borders.Top.Color
                : HasAuthoredValue(computed, "color") ? style.Color
                : OfficeColor.TryParse(element.GetAttribute("color") ?? string.Empty, OfficeColorSyntax.Css, out OfficeColor legacy) ? legacy
                : OfficeColor.Black;
            var none = new HtmlRenderBorderSide(0D, "none", color);
            style.Borders = new HtmlRenderBorderEdges(new HtmlRenderBorderSide(width, "solid", color), none, none, none);
            style.BorderDeclared = true;
        }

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
