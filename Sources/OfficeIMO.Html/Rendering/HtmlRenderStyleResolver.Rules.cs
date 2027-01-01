using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private static readonly OfficeColor RuleColor = OfficeColor.FromRgb(128, 128, 128), RuleBoxColor = OfficeColor.FromRgb(238, 238, 238);

    /// <summary>
    /// Draws a horizontal rule as a thin sunken box or a single line, which author borders or a background replace, and centers a rule
    /// that is narrower than its container unless its margins or align attribute say otherwise.
    /// </summary>
    private static void ApplyRuleDefaults(IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        // A background only takes the place of the line when the rule has a height to show it and the line has no color of its own.
        bool filled = (style.ExplicitHeight > 0D || style.MinHeight > 0D) && (style.BackgroundColor is { A: > 0 } || style.HasDeclaredBackgroundImage)
            && !HasAuthoredValue(computed, "border-top-color") && !HasAuthoredValue(computed, "border-color");
        bool plain = HasAuthoredValue(computed, "color") || element.HasAttribute("color") || element.HasAttribute("noshade");
        bool sized = HtmlLegacyAttributes.TryPixels(element.GetAttribute("size"), out double size);
        bool styled = new[] { "border-top-style", "border-right-style", "border-bottom-style", "border-left-style", "border-style" }
            .Any(property => HasAuthoredValue(computed, property)) || style.BorderDeclared;
        // Rules are two pixels thick unless they say otherwise.
        if (!sized) size = 2D;
        if (size >= 2D && !plain && !filled && (sized || !styled)) {
            // A rule without a line or color of its own is a sunken box.
            style.Borders = new HtmlRenderBorderEdges(
                ResolveDefaultBorderSide(computed, "border-top", style.Borders.Top, 1D, RuleBoxColor, "inset"),
                ResolveDefaultBorderSide(computed, "border-right", style.Borders.Right, 1D, RuleBoxColor, "inset"),
                ResolveDefaultBorderSide(computed, "border-bottom", style.Borders.Bottom, 1D, RuleBoxColor, "inset"),
                ResolveDefaultBorderSide(computed, "border-left", style.Borders.Left, 1D, RuleBoxColor, "inset"));
            if (!HasAuthoredValue(computed, "height") && style.AspectRatio == null) style.ExplicitHeight = Math.Min(size, 100D) - (style.BorderBox ? 0D : 2D);
            style.BorderDeclared = true;
            AlignRule(element, computed, style);
            return;
        }
        double lineWidth = sized || plain && !styled && !filled && !HasAuthoredValue(computed, "color")
            ? Math.Max(1D, Math.Min(size, 100D)) : filled ? 0D : 1D;
        OfficeColor lineColor = HasAuthoredValue(computed, "color") ? style.Color
            : HtmlLegacyAttributes.TryColor(element.GetAttribute("color"), out OfficeColor legacy) ? legacy
            : element.HasAttribute("noshade") ? RuleColor : HtmlRenderBorderStrokes.Tone(RuleBoxColor, dark: true);
        style.Borders = new HtmlRenderBorderEdges(
            ResolveSide("border-top", style.Borders.Top, lineWidth),
            ResolveSide("border-right", style.Borders.Right, 0D),
            ResolveSide("border-bottom", style.Borders.Bottom, 0D),
            ResolveSide("border-left", style.Borders.Left, 0D));
        style.BorderDeclared = true;
        AlignRule(element, computed, style);

        // A side with an authored line style is as wide as the line that browsers draw around a rule.
        HtmlRenderBorderSide ResolveSide(string side, HtmlRenderBorderSide authored, double defaultWidth) =>
            ResolveDefaultBorderSide(computed, side, authored,
                HasAuthoredValue(computed, side + "-style") || HasAuthoredValue(computed, "border-style") ? Math.Max(1D, defaultWidth) : defaultWidth, lineColor);
    }

    private static void AlignRule(IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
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
