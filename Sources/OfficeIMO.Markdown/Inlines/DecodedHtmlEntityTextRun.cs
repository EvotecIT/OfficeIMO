namespace OfficeIMO.Markdown;

/// <summary>
/// Plain text produced by decoding HTML entities inside supported inline HTML wrappers.
/// Keeps the decoded text in the AST while re-encoding angle brackets during Markdown rendering
/// so literal tag text does not become active HTML on roundtrip.
/// </summary>
internal sealed class DecodedHtmlEntityTextRun : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline, ILiteralTextMarkdownInline, IHtmlAppendableMarkdownInline {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    internal DecodedHtmlEntityTextRun(string text) {
        Text = text ?? string.Empty;
    }

    public string Text { get; }
    internal string? SourceText { get; private set; }
    internal MarkdownSourceSpan? SourceTextSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 1, value); }

    internal void SetMarkdownSyntaxMetadataSpans(string? sourceText, MarkdownSourceSpan? sourceTextSourceSpan) {
        SourceText = sourceText;
        SourceTextSourceSpan = sourceTextSourceSpan;
    }

    // White space written as a reference would be layout as a plain character.
    string IRenderableMarkdownInline.RenderMarkdown() => SourceText != null && Text is "\n" or "\r" or "\t" or " "
        ? SourceText!
        : MarkdownEscaper.EscapeLiteralTextForWriter(Text);
    string IRenderableMarkdownInline.RenderHtml() => HtmlTextEncoder.Encode(Text, HtmlRenderContext.Options);
    void IHtmlAppendableMarkdownInline.AppendHtml(StringBuilder builder) => HtmlTextEncoder.Append(builder, Text, HtmlRenderContext.Options);
    void IPlainTextMarkdownInline.AppendPlainText(System.Text.StringBuilder sb) => sb.Append(Text);

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (DecodedHtmlEntityTextRun)captured;
        SourceTextSourceSpan = source.SourceTextSourceSpan;
    }
}
