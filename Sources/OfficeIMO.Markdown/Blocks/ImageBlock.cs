namespace OfficeIMO.Markdown;

/// <summary>
/// Image block with optional title and caption.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ImageBlock : MarkdownBlock, IMarkdownBlock, ICaptionable, ISyntaxMarkdownBlock {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Image source path or URL.</summary>
    public string Path { get; }
    /// <summary>Optional hyperlink target wrapping the image.</summary>
    public string? Hyperlink { get; set; }
    /// <summary>Optional hyperlink title wrapping the image.</summary>
    public string? LinkTitle { get; set; }
    /// <summary>Optional hyperlink target attribute wrapping the image in HTML.</summary>
    public string? LinkTarget { get; set; }
    /// <summary>Optional hyperlink rel attribute wrapping the image in HTML.</summary>
    public string? LinkRel { get; set; }
    /// <summary>Alternative text.</summary>
    public string? AltText { get; }
    /// <summary>Plain-text alternate text used for HTML rendering and text extraction.</summary>
    public string? PlainAltText { get; }
    /// <summary>Source span for the image alternate-text token when parsed from markdown.</summary>
    public MarkdownSourceSpan? AltSourceSpan => AltSyntaxSpan;
    /// <summary>Source span for the image path token when parsed from markdown.</summary>
    public MarkdownSourceSpan? PathSourceSpan => SourceSyntaxSpan;
    /// <summary>Source span for the image title token when parsed from markdown.</summary>
    public MarkdownSourceSpan? TitleSourceSpan => TitleSyntaxSpan;
    /// <summary>Source span for the wrapping link URL token when parsed from markdown.</summary>
    public MarkdownSourceSpan? HyperlinkSourceSpan => LinkTargetSyntaxSpan;
    /// <summary>Source span for the wrapping link title token when parsed from markdown.</summary>
    public MarkdownSourceSpan? LinkTitleSourceSpan => LinkTitleSyntaxSpan;
    /// <summary>Optional title attribute.</summary>
    public string? Title { get; }
    /// <summary>Optional physical display width. Unitless Markdown and HTML hints are CSS pixels.</summary>
    public OfficeLength? Width { get; set; }
    /// <summary>Optional physical display height. Unitless Markdown and HTML hints are CSS pixels.</summary>
    public OfficeLength? Height { get; set; }
    /// <summary>Optional fallback image URL used when rendering preserved picture sources back to HTML.</summary>
    public string? PictureFallbackPath { get; set; }
    /// <summary>HTML-only responsive picture source metadata preserved from imported &lt;picture&gt; elements. Use <see cref="AddPictureSource"/> and <see cref="RemovePictureSource"/> to change it.</summary>
    public IReadOnlyList<ImagePictureSource> PictureSources => PictureSourceList;
    internal List<ImagePictureSource> PictureSourceList { get; } = new List<ImagePictureSource>();

    /// <summary>Adds a responsive picture source, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added source.</returns>
    public ImagePictureSource AddPictureSource(ImagePictureSource source, int? index = null) =>
        PictureSourceList.AddChild(source, index, nameof(source));

    /// <summary>Removes a responsive picture source.</summary>
    /// <returns><c>true</c> when the source was part of the image.</returns>
    public bool RemovePictureSource(ImagePictureSource source) => PictureSourceList.Remove(source);
    /// <inheritdoc />
    public string? Caption { get; set; }
    internal MarkdownSourceSpan? AltSyntaxSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 5, value); }
    internal MarkdownSourceSpan? SourceSyntaxSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 5, value); }
    internal MarkdownSourceSpan? TitleSyntaxSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 2); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 2, 5, value); }
    internal MarkdownSourceSpan? LinkTargetSyntaxSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 3); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 3, 5, value); }
    internal MarkdownSourceSpan? LinkTitleSyntaxSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 4); private set => WriteSourceSpanSlot(ref _sourceSpanSlots, 4, 5, value); }

    /// <summary>Create an image block with optional size hints.</summary>
    public ImageBlock(string path, string? altText = null, string? title = null, OfficeLength? width = null, OfficeLength? height = null, string? hyperlink = null, string? linkTitle = null, string? linkTarget = null, string? linkRel = null, string? plainAltText = null) {
        Path = path;
        AltText = altText;
        PlainAltText = plainAltText ?? altText;
        Title = title;
        Width = width;
        Height = height;
        Hyperlink = hyperlink;
        LinkTitle = linkTitle;
        LinkTarget = linkTarget;
        LinkRel = linkRel;
    }

    /// <inheritdoc />
    string IMarkdownBlock.RenderMarkdown() {
        var imageRenderingMode = MarkdownRenderContext.Options?.ImageRenderingMode ?? MarkdownImageRenderingMode.RichMarkdown;
        if (imageRenderingMode == MarkdownImageRenderingMode.Html
            || imageRenderingMode == MarkdownImageRenderingMode.HtmlWhenSized && (Width != null || Height != null)) {
            return ((IMarkdownBlock)this).RenderHtml();
        }

        string alt = MarkdownEscaper.EscapeImageAlt(AltText ?? string.Empty);
        string title = MarkdownEscaper.FormatOptionalTitle(Title);
        System.Text.StringBuilder sb = new System.Text.StringBuilder();
        string imageMarkdown = $"![{alt}]({MarkdownEscaper.EscapeImageSrc(Path)}{title})";
        if (!string.IsNullOrWhiteSpace(Hyperlink)) {
            sb.Append($"[{imageMarkdown}]({MarkdownEscaper.EscapeLinkUrl(Hyperlink!)}{MarkdownEscaper.FormatOptionalTitle(LinkTitle)})");
        } else {
            sb.Append(imageMarkdown);
        }
        sb.Append(MarkdownAttributeBlockRenderer.RenderInlineTrailing(Attributes));
        if (imageRenderingMode == MarkdownImageRenderingMode.RichMarkdown && (Width != null || Height != null)) {
            var w = Width != null ? $"width={OfficeIMO.Core.Internal.OfficeRoundTripText.Format(Width.Value.ToPixels(), System.Globalization.CultureInfo.InvariantCulture)}" : string.Empty;
            var h = Height != null ? $"height={OfficeIMO.Core.Internal.OfficeRoundTripText.Format(Height.Value.ToPixels(), System.Globalization.CultureInfo.InvariantCulture)}" : string.Empty;
            var sep = (w != string.Empty && h != string.Empty) ? " " : string.Empty;
            sb.Append($"{{{w}{sep}{h}}}");
        }
        sb.AppendLine();
        if (!string.IsNullOrWhiteSpace(Caption)) sb.AppendLine("_" + Caption + "_");
        return sb.ToString().TrimEnd();
    }

    /// <inheritdoc />
    string IMarkdownBlock.RenderHtml() {
        var o = HtmlRenderContext.Options;
        string alt = HtmlTextEncoder.Encode(PlainAltText ?? string.Empty, o);
        string title = string.IsNullOrEmpty(Title) ? string.Empty : $" title=\"{HtmlTextEncoder.Encode(Title!, o)}\"";
        string size = string.Empty;
        string sizeStyle = string.Empty;
        AppendHtmlDimension("width", Width, ref size, ref sizeStyle);
        AppendHtmlDimension("height", Height, ref size, ref sizeStyle);
        if (!UrlOriginPolicy.IsAllowedHttpImage(o, Path)) {
            string captionBlocked = string.IsNullOrWhiteSpace(Caption) ? string.Empty : $"<div class=\"caption\">{HtmlTextEncoder.Encode(Caption!, o)}</div>";
            return ImageHtmlAttributes.BuildBlockedPlaceholder(PlainAltText, o) + captionBlocked;
        }
        var extra = ImageHtmlAttributes.BuildImageAttributes(o, Path);
        var imageAttributes = Attributes;
        if (sizeStyle.Length > 0) {
            var values = Attributes.Attributes.ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.OrdinalIgnoreCase);
            values.TryGetValue("style", out string? existingStyle);
            values.Remove("style");
            // Generated numeric dimensions remain safe when raw HTML styles are filtered.
            string retainedStyle = (o?.RawHtmlHandling ?? MarkdownRawHtmlHandling.Allow) == MarkdownRawHtmlHandling.Allow
                ? (existingStyle ?? string.Empty).TrimEnd().TrimEnd(';')
                : string.Empty;
            string style = (retainedStyle.Length == 0 ? string.Empty : retainedStyle + ";") + sizeStyle;
            size += " style=\"" + HtmlTextEncoder.Encode(style, o) + "\"";
            imageAttributes = MarkdownAttributeSet.Create(Attributes.ElementId, Attributes.Classes, values);
        }
        var attributes = MarkdownHtmlAttributes.Render(imageAttributes, o);
        string img = $"<img src=\"{HtmlAttributeUrlEncoder.Encode(GetRenderedFallbackImagePath(o), o)}\" alt=\"{alt}\"{title}{size}{extra}{attributes} />";
        if (PictureSources.Count > 0) {
            img = BuildPictureHtml(o, img);
        }
        if (!string.IsNullOrWhiteSpace(Hyperlink) && UrlOriginPolicy.IsAllowedHttpLink(o, Hyperlink!)) {
            string linkExtra = BuildLinkHtmlAttributes(o, Hyperlink!, LinkTarget, LinkRel);
            string linkTitle = string.IsNullOrEmpty(LinkTitle) ? string.Empty : $" title=\"{HtmlTextEncoder.Encode(LinkTitle!, o)}\"";
            img = $"<a href=\"{HtmlAttributeUrlEncoder.Encode(Hyperlink!, o)}\"{linkTitle}{linkExtra}>{img}</a>";
        }
        string caption = string.IsNullOrWhiteSpace(Caption) ? string.Empty : $"<div class=\"caption\">{HtmlTextEncoder.Encode(Caption!, o)}</div>";
        return img + caption;
    }

    // HTML dimensions are integer CSS pixels; preserve fractional pixels in CSS instead.
    private static void AppendHtmlDimension(string name, OfficeLength? length, ref string attributes, ref string style) {
        if (!length.HasValue) return;
        double pixels = length.Value.ToPixels();
        string value = OfficeIMO.Core.Internal.OfficeRoundTripText.Format(pixels, System.Globalization.CultureInfo.InvariantCulture);
        if (pixels >= 0 && pixels == Math.Truncate(pixels)) {
            attributes += " " + name + "=\"" + value + "\"";
        } else {
            style += name + ":" + value + "px;";
        }
    }

    private string GetRenderedFallbackImagePath(MarkdownHtmlExportOptions? options) {
        if (!string.IsNullOrWhiteSpace(PictureFallbackPath) && UrlOriginPolicy.IsAllowedHttpImage(options, PictureFallbackPath!)) {
            return PictureFallbackPath!;
        }

        return Path;
    }

    private string BuildPictureHtml(MarkdownHtmlExportOptions? options, string imgHtml) {
        var sb = new System.Text.StringBuilder();
        sb.Append("<picture>");
        for (int i = 0; i < PictureSources.Count; i++) {
            var source = PictureSources[i];
            if (source == null || string.IsNullOrWhiteSpace(source.Path)) {
                continue;
            }

            string srcSet = NormalizeAttributeValue(source.SrcSet) ?? source.Path;
            string allowedSrcSet = UrlOriginPolicy.FilterAllowedImageSrcSet(options, srcSet);
            if (allowedSrcSet.Length == 0) {
                continue;
            }

            sb.Append("<source srcset=\"")
                .Append(HtmlAttributeUrlEncoder.EncodeSrcSet(allowedSrcSet, options))
                .Append('"');
            AppendAttribute(sb, "media", NormalizeAttributeValue(source.Media), options);
            AppendAttribute(sb, "type", NormalizeAttributeValue(source.Type), options);
            AppendAttribute(sb, "sizes", NormalizeAttributeValue(source.Sizes), options);
            sb.Append(" />");
        }

        sb.Append(imgHtml);
        sb.Append("</picture>");
        return sb.ToString();
    }

    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) {
        var nodes = new List<MarkdownSyntaxNode>();
        if (!string.IsNullOrEmpty(AltText)) {
            nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.ImageAlt, AltSyntaxSpan, AltText));
        }

        nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.ImageSource, SourceSyntaxSpan, Path));

        if (!string.IsNullOrEmpty(Hyperlink)) {
            nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.ImageLinkTarget, LinkTargetSyntaxSpan, Hyperlink));
        }

        if (!string.IsNullOrEmpty(LinkTitle)) {
            nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.ImageLinkTitle, LinkTitleSyntaxSpan, LinkTitle));
        }

        if (!string.IsNullOrEmpty(LinkTarget)) {
            nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.ImageLinkHtmlTarget, span, LinkTarget));
        }

        if (!string.IsNullOrEmpty(LinkRel)) {
            nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.ImageLinkHtmlRel, span, LinkRel));
        }

        if (!string.IsNullOrEmpty(Title)) {
            nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.ImageTitle, TitleSyntaxSpan, Title));
        }

        return new MarkdownSyntaxNode(
            MarkdownSyntaxKind.Image,
            span,
            ((IMarkdownBlock)this).RenderMarkdown(),
            nodes,
            this);
    }

    internal void SetMarkdownSyntaxMetadataSpans(
        MarkdownSourceSpan? altSpan,
        MarkdownSourceSpan? sourceSpan,
        MarkdownSourceSpan? titleSpan,
        MarkdownSourceSpan? linkTargetSpan,
        MarkdownSourceSpan? linkTitleSpan) {
        AltSyntaxSpan = altSpan;
        SourceSyntaxSpan = sourceSpan;
        TitleSyntaxSpan = titleSpan;
        LinkTargetSyntaxSpan = linkTargetSpan;
        LinkTitleSyntaxSpan = linkTitleSpan;
    }

    internal void CopyMarkdownSyntaxMetadataSpansFrom(ImageBlock? source) {
        if (source == null) {
            return;
        }

        SetMarkdownSyntaxMetadataSpans(
            source.AltSyntaxSpan,
            source.SourceSyntaxSpan,
            source.TitleSyntaxSpan,
            source.LinkTargetSyntaxSpan,
            source.LinkTitleSyntaxSpan);
    }

    private static string BuildLinkHtmlAttributes(MarkdownHtmlExportOptions? options, string url, string? explicitTarget, string? explicitRel) {
        var generated = LinkHtmlAttributes.BuildExternalLinkAttributes(options, url);
        var target = NormalizeAttributeValue(explicitTarget);
        var rel = NormalizeAttributeValue(explicitRel);
        var referrerPolicy = ExtractAttributeValue(generated, "referrerpolicy");

        if (string.IsNullOrEmpty(target)) {
            target = ExtractAttributeValue(generated, "target");
        }

        if (string.IsNullOrEmpty(rel)) {
            rel = ExtractAttributeValue(generated, "rel");
        }

        rel = HardenRelForTarget(target, rel);

        var sb = new System.Text.StringBuilder();
        AppendAttribute(sb, "target", target, options);
        AppendAttribute(sb, "rel", rel, options);
        AppendAttribute(sb, "referrerpolicy", referrerPolicy, options);
        return sb.ToString();
    }

    private static string? NormalizeAttributeValue(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return null;
        }

        string trimmed = value!.Trim();
        return trimmed.Length == 0 ? null : trimmed;
    }

    private static string? ExtractAttributeValue(string htmlAttributes, string attributeName) {
        if (string.IsNullOrWhiteSpace(htmlAttributes) || string.IsNullOrWhiteSpace(attributeName)) {
            return null;
        }

        string pattern = attributeName + "=\"";
        int start = htmlAttributes.IndexOf(pattern, StringComparison.OrdinalIgnoreCase);
        if (start < 0) {
            return null;
        }

        start += pattern.Length;
        int end = htmlAttributes.IndexOf('"', start);
        if (end < 0) {
            return null;
        }

        string encoded = htmlAttributes.Substring(start, end - start);
        return System.Net.WebUtility.HtmlDecode(encoded);
    }

    private static string? HardenRelForTarget(string? target, string? rel) {
        if (!string.Equals(target, "_blank", StringComparison.OrdinalIgnoreCase)) {
            return rel;
        }

        var normalizedRel = NormalizeAttributeValue(rel) ?? string.Empty;
        normalizedRel = AppendTokenIfMissing(normalizedRel, "noopener");
        normalizedRel = AppendTokenIfMissing(normalizedRel, "noreferrer");
        return normalizedRel;
    }

    private static string AppendTokenIfMissing(string value, string token) {
        if (string.IsNullOrWhiteSpace(token)) {
            return value;
        }

        var tokenParts = (value ?? string.Empty)
            .Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        if (tokenParts.Any(existing => string.Equals(existing, token, StringComparison.OrdinalIgnoreCase))) {
            return value ?? string.Empty;
        }

        return string.IsNullOrWhiteSpace(value) ? token : value + " " + token;
    }

    private static void AppendAttribute(System.Text.StringBuilder sb, string attributeName, string? value, MarkdownHtmlExportOptions? options) {
        if (string.IsNullOrEmpty(value)) {
            return;
        }

        sb.Append(' ')
            .Append(attributeName)
            .Append("=\"")
            .Append(HtmlTextEncoder.Encode(value, options))
            .Append('"');
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (ImageBlock)captured;
        AltSyntaxSpan = source.AltSyntaxSpan;
        SourceSyntaxSpan = source.SourceSyntaxSpan;
        TitleSyntaxSpan = source.TitleSyntaxSpan;
        LinkTargetSyntaxSpan = source.LinkTargetSyntaxSpan;
        LinkTitleSyntaxSpan = source.LinkTitleSyntaxSpan;
    }
}
