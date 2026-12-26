namespace OfficeIMO.Markdown;

/// <summary>
/// Standalone inline image: ![alt](src "title").
/// </summary>
public sealed class ImageInline : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline, IMarkdownInlineAuxiliarySyntaxMetadataOwner, IHtmlAppendableMarkdownInline {
    MarkdownInlineAuxiliarySyntaxMetadata? IMarkdownInlineAuxiliarySyntaxMetadataOwner.AuxiliarySyntaxMetadata { get; set; }
    /// <summary>Alternate text for the image.</summary>
    public string AltText { get; }
    /// <summary>Plain-text alternate text used for HTML rendering and text extraction.</summary>
    public string PlainAltText { get; }
    /// <summary>Image source URL or data URI.</summary>
    public string Src { get; }
    /// <summary>Optional title attribute shown as tooltip in HTML.</summary>
    public string? Title { get; }
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Source span for the image alternate-text token when parsed from markdown.</summary>
    public MarkdownSourceSpan? AltSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 3, value); }
    /// <summary>Source span for the image source token when parsed from markdown.</summary>
    public MarkdownSourceSpan? SrcSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 3, value); }
    /// <summary>Source span for the optional image title token when parsed from markdown.</summary>
    public MarkdownSourceSpan? TitleSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 2); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 2, 3, value); }
    /// <summary>Creates a new inline image.</summary>
    public ImageInline(string altText, string src, string? title = null, string? plainAltText = null) {
        AltText = altText ?? string.Empty;
        PlainAltText = plainAltText ?? AltText;
        Src = src ?? string.Empty;
        Title = title;
    }

    internal void SetMarkdownSyntaxMetadataSpans(
        MarkdownSourceSpan? altSourceSpan,
        MarkdownSourceSpan? srcSourceSpan,
        MarkdownSourceSpan? titleSourceSpan) {
        AltSourceSpan = altSourceSpan;
        SrcSourceSpan = srcSourceSpan;
        TitleSourceSpan = titleSourceSpan;
    }

    internal string RenderMarkdown() {
        if ((MarkdownRenderContext.Options?.ImageRenderingMode ?? MarkdownImageRenderingMode.RichMarkdown) == MarkdownImageRenderingMode.Html) {
            return RenderHtml();
        }

        var title = MarkdownEscaper.FormatOptionalTitle(Title);
        return $"![{MarkdownEscaper.EscapePlainImageAlt(PlainAltText)}]({MarkdownEscaper.EscapeLinkUrl(Src)}{title})";
    }
    internal string RenderHtml() {
        var sb = new StringBuilder();
        AppendHtml(sb);
        return sb.ToString();
    }
    internal void AppendHtml(StringBuilder sb) {
        var o = HtmlRenderContext.Options;
        if (!UrlOriginPolicy.IsAllowedHttpImage(o, Src)) {
            sb.Append(ImageHtmlAttributes.BuildBlockedPlaceholder(PlainAltText, o));
            return;
        }

        sb.Append("<img src=\"").Append(HtmlAttributeUrlEncoder.Encode(Src, o)).Append("\" alt=\"");
        HtmlTextEncoder.Append(sb, PlainAltText, o);
        sb.Append('"');
        if (!string.IsNullOrEmpty(Title)) {
            sb.Append(" title=\"");
            HtmlTextEncoder.Append(sb, Title, o);
            sb.Append('"');
        }

        sb.Append(ImageHtmlAttributes.BuildImageAttributes(o, Src)).Append(" />");
    }
    string IRenderableMarkdownInline.RenderMarkdown() => RenderMarkdown();
    string IRenderableMarkdownInline.RenderHtml() => RenderHtml();
    void IHtmlAppendableMarkdownInline.AppendHtml(StringBuilder builder) => AppendHtml(builder);
    void IPlainTextMarkdownInline.AppendPlainText(System.Text.StringBuilder sb) => sb.Append(PlainAltText);

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (ImageInline)captured;
        AltSourceSpan = source.AltSourceSpan;
        SrcSourceSpan = source.SrcSourceSpan;
        TitleSourceSpan = source.TitleSourceSpan;
    }
}
