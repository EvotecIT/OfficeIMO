namespace OfficeIMO.Markdown;

/// <summary>
/// Inline that renders a linked image, e.g. [![alt](img)](href).
/// Useful for badges (Shields.io).
/// </summary>
public sealed class ImageLinkInline : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline, IMarkdownInlineAuxiliarySyntaxMetadataOwner {
    MarkdownInlineAuxiliarySyntaxMetadata? IMarkdownInlineAuxiliarySyntaxMetadataOwner.AuxiliarySyntaxMetadata { get; set; }
    /// <summary>Alternative text for the image.</summary>
    public string AltText { get; }
    /// <summary>Plain-text alternate text used for HTML rendering and text extraction.</summary>
    public string PlainAltText { get; }
    /// <summary>Image source URL (e.g., a Shields.io badge).</summary>
    public string ImageUrl { get; }
    /// <summary>Link target URL.</summary>
    public string LinkUrl { get; }
    /// <summary>Optional image title.</summary>
    public string? Title { get; }
    /// <summary>Optional hyperlink title.</summary>
    public string? LinkTitle { get; }
    /// <summary>Source span for the image alternate-text token when parsed from markdown.</summary>
    public MarkdownSourceSpan? AltSourceSpan { get => ReadSourceInformation(ref field); internal set => WriteSourceInformation(ref field, value); }
    /// <summary>Source span for the embedded image URL token when parsed from markdown.</summary>
    public MarkdownSourceSpan? ImageUrlSourceSpan { get => ReadSourceInformation(ref field); internal set => WriteSourceInformation(ref field, value); }
    /// <summary>Source span for the optional embedded image title token when parsed from markdown.</summary>
    public MarkdownSourceSpan? TitleSourceSpan { get => ReadSourceInformation(ref field); internal set => WriteSourceInformation(ref field, value); }
    /// <summary>Source span for the wrapping link URL token when parsed from markdown.</summary>
    public MarkdownSourceSpan? LinkUrlSourceSpan { get => ReadSourceInformation(ref field); internal set => WriteSourceInformation(ref field, value); }
    /// <summary>Source span for the optional wrapping link title token when parsed from markdown.</summary>
    public MarkdownSourceSpan? LinkTitleSourceSpan { get => ReadSourceInformation(ref field); internal set => WriteSourceInformation(ref field, value); }
    /// <summary>Creates a linked image inline.</summary>
    public ImageLinkInline(string altText, string imageUrl, string linkUrl, string? title = null, string? linkTitle = null, string? plainAltText = null) {
        AltText = altText ?? string.Empty;
        PlainAltText = plainAltText ?? AltText;
        ImageUrl = imageUrl ?? string.Empty;
        LinkUrl = linkUrl ?? string.Empty;
        Title = title;
        LinkTitle = linkTitle;
    }

    internal void SetMarkdownSyntaxMetadataSpans(
        MarkdownSourceSpan? altSourceSpan,
        MarkdownSourceSpan? imageUrlSourceSpan,
        MarkdownSourceSpan? titleSourceSpan,
        MarkdownSourceSpan? linkUrlSourceSpan,
        MarkdownSourceSpan? linkTitleSourceSpan) {
        AltSourceSpan = altSourceSpan;
        ImageUrlSourceSpan = imageUrlSourceSpan;
        TitleSourceSpan = titleSourceSpan;
        LinkUrlSourceSpan = linkUrlSourceSpan;
        LinkTitleSourceSpan = linkTitleSourceSpan;
    }

    internal string RenderMarkdown() {
        if ((MarkdownRenderContext.Options?.ImageRenderingMode ?? MarkdownImageRenderingMode.RichMarkdown) == MarkdownImageRenderingMode.Html) {
            return RenderHtml();
        }

        var title = MarkdownEscaper.FormatOptionalTitle(Title);
        var linkTitle = MarkdownEscaper.FormatOptionalTitle(LinkTitle);
        return $"[![{MarkdownEscaper.EscapeImageAlt(AltText)}]({MarkdownEscaper.EscapeImageSrc(ImageUrl)}{title})]({MarkdownEscaper.EscapeLinkUrl(LinkUrl)}{linkTitle})";
    }
    internal string RenderHtml() {
        var o = HtmlRenderContext.Options;
        var title = string.IsNullOrEmpty(Title) ? string.Empty : $" title=\"{HtmlTextEncoder.Encode(Title!, o)}\"";
        var linkTitle = string.IsNullOrEmpty(LinkTitle) ? string.Empty : $" title=\"{HtmlTextEncoder.Encode(LinkTitle!, o)}\"";
        bool linkAllowed = UrlOriginPolicy.IsAllowedHttpLink(o, LinkUrl);
        bool imageAllowed = UrlOriginPolicy.IsAllowedHttpImage(o, ImageUrl);

        var imgExtra = imageAllowed ? ImageHtmlAttributes.BuildImageAttributes(o, ImageUrl) : string.Empty;
        var extra = linkAllowed ? LinkHtmlAttributes.BuildExternalLinkAttributes(o, LinkUrl) : string.Empty;

        if (!linkAllowed && !imageAllowed) return ImageHtmlAttributes.BuildBlockedPlaceholder(PlainAltText, o);
        if (!imageAllowed) {
            return $"<a href=\"{HtmlAttributeUrlEncoder.Encode(LinkUrl, o)}\"{linkTitle}{extra}>{HtmlTextEncoder.Encode(PlainAltText, o)}</a>";
        }
        if (!linkAllowed) {
            return $"<img src=\"{HtmlAttributeUrlEncoder.Encode(ImageUrl, o)}\" alt=\"{HtmlTextEncoder.Encode(PlainAltText, o)}\"{title}{imgExtra} />";
        }

        return $"<a href=\"{HtmlAttributeUrlEncoder.Encode(LinkUrl, o)}\"{linkTitle}{extra}><img src=\"{HtmlAttributeUrlEncoder.Encode(ImageUrl, o)}\" alt=\"{HtmlTextEncoder.Encode(PlainAltText, o)}\"{title}{imgExtra} /></a>";
    }
    string IRenderableMarkdownInline.RenderMarkdown() => RenderMarkdown();
    string IRenderableMarkdownInline.RenderHtml() => RenderHtml();
    void IPlainTextMarkdownInline.AppendPlainText(System.Text.StringBuilder sb) => sb.Append(PlainAltText);

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (ImageLinkInline)captured;
        AltSourceSpan = source.AltSourceSpan;
        ImageUrlSourceSpan = source.ImageUrlSourceSpan;
        TitleSourceSpan = source.TitleSourceSpan;
        LinkUrlSourceSpan = source.LinkUrlSourceSpan;
        LinkTitleSourceSpan = source.LinkTitleSourceSpan;
    }
}
