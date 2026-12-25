namespace OfficeIMO.Markdown;

/// <summary>
/// Inline that renders a linked image, e.g. [![alt](img)](href).
/// Useful for badges (Shields.io).
/// </summary>
public sealed class ImageLinkInline : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline, IMarkdownInlineAuxiliarySyntaxMetadataOwner {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    MarkdownInlineAuxiliarySyntaxMetadata? IMarkdownInlineAuxiliarySyntaxMetadataOwner.AuxiliarySyntaxMetadata { get; set; }
    /// <summary>Alternative text for the image.</summary>
    public string AltText { get; }
    /// <summary>Plain-text alternate text used for HTML rendering and text extraction.</summary>
    public string PlainAltText { get; }
    /// <summary>Image source URL (e.g., a Shields.io badge).</summary>
    public string ImageUrl { get; }
    /// <summary>Link target URL.</summary>
    public string Hyperlink { get; }
    /// <summary>Optional image title.</summary>
    public string? Title { get; }
    /// <summary>Optional hyperlink title.</summary>
    public string? LinkTitle { get; }
    /// <summary>Source span for the image alternate-text token when parsed from markdown.</summary>
    public MarkdownSourceSpan? AltSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 5, value); }
    /// <summary>Source span for the embedded image URL token when parsed from markdown.</summary>
    public MarkdownSourceSpan? ImageUrlSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 5, value); }
    /// <summary>Source span for the optional embedded image title token when parsed from markdown.</summary>
    public MarkdownSourceSpan? TitleSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 2); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 2, 5, value); }
    /// <summary>Source span for the wrapping link URL token when parsed from markdown.</summary>
    public MarkdownSourceSpan? HyperlinkSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 3); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 3, 5, value); }
    /// <summary>Source span for the optional wrapping link title token when parsed from markdown.</summary>
    public MarkdownSourceSpan? LinkTitleSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 4); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 4, 5, value); }
    /// <summary>Creates a linked image inline.</summary>
    public ImageLinkInline(string altText, string imageUrl, string hyperlink, string? title = null, string? linkTitle = null, string? plainAltText = null) {
        AltText = altText ?? string.Empty;
        PlainAltText = plainAltText ?? AltText;
        ImageUrl = imageUrl ?? string.Empty;
        Hyperlink = hyperlink ?? string.Empty;
        Title = title;
        LinkTitle = linkTitle;
    }

    internal void SetMarkdownSyntaxMetadataSpans(
        MarkdownSourceSpan? altSourceSpan,
        MarkdownSourceSpan? imageUrlSourceSpan,
        MarkdownSourceSpan? titleSourceSpan,
        MarkdownSourceSpan? hyperlinkSourceSpan,
        MarkdownSourceSpan? linkTitleSourceSpan) {
        AltSourceSpan = altSourceSpan;
        ImageUrlSourceSpan = imageUrlSourceSpan;
        TitleSourceSpan = titleSourceSpan;
        HyperlinkSourceSpan = hyperlinkSourceSpan;
        LinkTitleSourceSpan = linkTitleSourceSpan;
    }

    internal string RenderMarkdown() {
        if ((MarkdownRenderContext.Options?.ImageRenderingMode ?? MarkdownImageRenderingMode.RichMarkdown) == MarkdownImageRenderingMode.Html) {
            return RenderHtml();
        }

        var title = MarkdownEscaper.FormatOptionalTitle(Title);
        var linkTitle = MarkdownEscaper.FormatOptionalTitle(LinkTitle);
        return $"[![{MarkdownEscaper.EscapePlainImageAlt(PlainAltText)}]({MarkdownEscaper.EscapeLinkUrl(ImageUrl)}{title})]({MarkdownEscaper.EscapeLinkUrl(Hyperlink)}{linkTitle})";
    }
    internal string RenderHtml() {
        var o = HtmlRenderContext.Options;
        var title = string.IsNullOrEmpty(Title) ? string.Empty : $" title=\"{HtmlTextEncoder.Encode(Title!, o)}\"";
        var linkTitle = string.IsNullOrEmpty(LinkTitle) ? string.Empty : $" title=\"{HtmlTextEncoder.Encode(LinkTitle!, o)}\"";
        bool linkAllowed = UrlOriginPolicy.IsAllowedHttpLink(o, Hyperlink);
        bool imageAllowed = UrlOriginPolicy.IsAllowedHttpImage(o, ImageUrl);

        var imgExtra = imageAllowed ? ImageHtmlAttributes.BuildImageAttributes(o, ImageUrl) : string.Empty;
        var extra = linkAllowed ? LinkHtmlAttributes.BuildExternalLinkAttributes(o, Hyperlink) : string.Empty;

        if (!linkAllowed && !imageAllowed) return ImageHtmlAttributes.BuildBlockedPlaceholder(PlainAltText, o);
        if (!imageAllowed) {
            return $"<a href=\"{HtmlAttributeUrlEncoder.Encode(Hyperlink, o)}\"{linkTitle}{extra}>{HtmlTextEncoder.Encode(PlainAltText, o)}</a>";
        }
        if (!linkAllowed) {
            return $"<img src=\"{HtmlAttributeUrlEncoder.Encode(ImageUrl, o)}\" alt=\"{HtmlTextEncoder.Encode(PlainAltText, o)}\"{title}{imgExtra} />";
        }

        return $"<a href=\"{HtmlAttributeUrlEncoder.Encode(Hyperlink, o)}\"{linkTitle}{extra}><img src=\"{HtmlAttributeUrlEncoder.Encode(ImageUrl, o)}\" alt=\"{HtmlTextEncoder.Encode(PlainAltText, o)}\"{title}{imgExtra} /></a>";
    }
    string IRenderableMarkdownInline.RenderMarkdown() => RenderMarkdown();
    string IRenderableMarkdownInline.RenderHtml() => RenderHtml();
    void IPlainTextMarkdownInline.AppendPlainText(System.Text.StringBuilder sb) => sb.Append(PlainAltText);

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (ImageLinkInline)captured;
        AltSourceSpan = source.AltSourceSpan;
        ImageUrlSourceSpan = source.ImageUrlSourceSpan;
        TitleSourceSpan = source.TitleSourceSpan;
        HyperlinkSourceSpan = source.HyperlinkSourceSpan;
        LinkTitleSourceSpan = source.LinkTitleSourceSpan;
    }
}
