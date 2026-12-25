using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>The declarations and parent that a box style was resolved from.</summary>
internal sealed class HtmlRenderStyleOrigin {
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
}
