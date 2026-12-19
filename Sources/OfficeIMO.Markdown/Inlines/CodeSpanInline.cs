namespace OfficeIMO.Markdown;

/// <summary>
/// Inline code span.
/// </summary>
public sealed class CodeSpanInline : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline, IMarkdownInlineAuxiliarySyntaxMetadataOwner, IHtmlAppendableMarkdownInline {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    MarkdownInlineAuxiliarySyntaxMetadata? IMarkdownInlineAuxiliarySyntaxMetadataOwner.AuxiliarySyntaxMetadata { get; set; }
    /// <summary>Code content.</summary>
    public string Text { get; }
    /// <summary>Source span for the code content token when parsed from markdown.</summary>
    public MarkdownSourceSpan? ContentSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 1, value); }
    /// <summary>Creates an inline code span.</summary>
    public CodeSpanInline(string text) { Text = text ?? string.Empty; }

    internal void SetMarkdownSyntaxMetadataSpans(MarkdownSourceSpan? contentSourceSpan) {
        ContentSourceSpan = contentSourceSpan;
    }

    internal string RenderMarkdown() {
        return MarkdownFence.BuildSafeCodeSpan(Text);
    }
    internal string RenderHtml() => "<code>" + HtmlTextEncoder.Encode(Text, HtmlRenderContext.Options) + "</code>";
    internal void AppendHtml(StringBuilder sb) {
        sb.Append("<code>");
        HtmlTextEncoder.Append(sb, Text, HtmlRenderContext.Options);
        sb.Append("</code>");
    }
    string IRenderableMarkdownInline.RenderMarkdown() => RenderMarkdown();
    string IRenderableMarkdownInline.RenderHtml() => RenderHtml();
    void IHtmlAppendableMarkdownInline.AppendHtml(StringBuilder builder) => AppendHtml(builder);
    void IPlainTextMarkdownInline.AppendPlainText(System.Text.StringBuilder sb) => sb.Append(Text);

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (CodeSpanInline)captured;
        ContentSourceSpan = source.ContentSourceSpan;
    }
}
