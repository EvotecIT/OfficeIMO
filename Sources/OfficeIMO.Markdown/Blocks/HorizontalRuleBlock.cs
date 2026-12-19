namespace OfficeIMO.Markdown;

/// <summary>
/// Horizontal rule (thematic break). Rendered as --- in Markdown and <hr /> in HTML.
/// </summary>
public sealed class HorizontalRuleBlock : MarkdownBlock, IMarkdownBlock, ISyntaxMarkdownBlock {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Source span of the thematic-break marker token when parsed from markdown.</summary>
    public MarkdownSourceSpan? MarkerSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 1, value); }
    /// <summary>Exact thematic-break marker text when parsed from markdown.</summary>
    public string? MarkerText { get; internal set; }

    string IMarkdownBlock.RenderMarkdown() {
        var attributes = MarkdownAttributeBlockRenderer.RenderInlineTrailing(Attributes);
        return string.IsNullOrEmpty(attributes) ? "---" : "--- " + attributes;
    }

    string IMarkdownBlock.RenderHtml() {
        var attributes = MarkdownHtmlAttributes.Render(Attributes, HtmlRenderContext.Options);
        return string.IsNullOrEmpty(attributes) ? "<hr />" : "<hr" + attributes + " />";
    }
    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) {
        var markerSpan = MarkerSourceSpan ?? span;
        var markerText = MarkerText ?? "---";
        var children = markerSpan.HasValue
            ? new[] { new MarkdownSyntaxNode(MarkdownSyntaxKind.ThematicBreakMarker, markerSpan.Value, markerText) }
            : Array.Empty<MarkdownSyntaxNode>();

        return new MarkdownSyntaxNode(MarkdownSyntaxKind.HorizontalRule, span ?? markerSpan, "---", children, this);
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (HorizontalRuleBlock)captured;
        MarkerSourceSpan = source.MarkerSourceSpan;
    }
}
