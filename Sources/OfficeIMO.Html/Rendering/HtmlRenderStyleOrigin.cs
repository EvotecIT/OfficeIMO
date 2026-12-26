using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>The declarations and parent that a box style was resolved from.</summary>
internal sealed class HtmlRenderStyleOrigin {
    private Action<HtmlRenderBoxStyle>? _adjustment;

    internal HtmlRenderStyleOrigin(IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle? parent, string pseudoSemanticRole) {
        Element = element;
        Computed = computed;
        Parent = parent;
        PseudoSemanticRole = pseudoSemanticRole;
    }

    internal IElement Element { get; }
    internal HtmlComputedStyle Computed { get; }
    internal HtmlRenderBoxStyle? Parent { get; }
    /// <summary>The role of a pseudo-element, or empty for the element itself.</summary>
    internal string PseudoSemanticRole { get; }

    /// <summary>
    /// Applies a change that belongs to a run's text rather than its declarations, such as synthesized small caps,
    /// and records it so the style keeps it when it is resolved again.
    /// </summary>
    internal static HtmlRenderBoxStyle Adjust(HtmlRenderBoxStyle style, Action<HtmlRenderBoxStyle> adjustment) {
        HtmlRenderBoxStyle adjusted = style.Clone();
        adjustment(adjusted);
        if (style.Origin is HtmlRenderStyleOrigin origin) {
            adjusted.Origin = new HtmlRenderStyleOrigin(origin.Element, origin.Computed, origin.Parent, origin.PseudoSemanticRole) {
                _adjustment = adjustment
            };
        }
        return adjusted;
    }

    internal HtmlRenderBoxStyle Readjust(HtmlRenderBoxStyle resolved) => _adjustment == null ? resolved : Adjust(resolved, _adjustment);
}
