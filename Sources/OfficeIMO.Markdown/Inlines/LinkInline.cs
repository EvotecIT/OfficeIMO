namespace OfficeIMO.Markdown;

/// <summary>
/// Hyperlink inline.
/// </summary>
public sealed class LinkInline : MarkdownInline, IRenderableMarkdownInline, IPlainTextMarkdownInline, IInlineContainerMarkdownInline, IMarkdownInlineAuxiliarySyntaxMetadataOwner, IHtmlAppendableMarkdownInline, IMarkdownAppendableMarkdownInline {
    MarkdownInlineAuxiliarySyntaxMetadata? IMarkdownInlineAuxiliarySyntaxMetadataOwner.AuxiliarySyntaxMetadata { get; set; }
    /// <summary>Link text.</summary>
    public string Text { get; }
    /// <summary>Destination URL.</summary>
    public string Url { get; }
    /// <summary>Optional title shown as a tooltip in HTML.</summary>
    public string? Title { get; }
    /// <summary>Optional HTML target attribute preserved from richer sources.</summary>
    public string? LinkTarget { get; }
    /// <summary>Optional HTML rel attribute preserved from richer sources.</summary>
    public string? LinkRel { get; }
    /// <summary>Source span for the link URL token when parsed from markdown.</summary>
    public MarkdownSourceSpan? UrlSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 3); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 3, 4, value); }
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Source span for the optional link title token when parsed from markdown.</summary>
    public MarkdownSourceSpan? TitleSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 4, value); }
    /// <summary>Source span for the optional HTML target attribute when imported from richer sources.</summary>
    public MarkdownSourceSpan? HtmlTargetSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 4, value); }
    /// <summary>Source span for the optional HTML rel attribute when imported from richer sources.</summary>
    public MarkdownSourceSpan? HtmlRelSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 2); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 2, 4, value); }

    // Optional richer label representation (produced by the reader). When present, RenderHtml/RenderMarkdown
    // uses it instead of the plain Text property.
    /// <summary>
    /// Optional richer inline representation of the link label when the reader parsed nested formatting.
    /// When present, renderers and converters can preserve label formatting instead of flattening to plain text.
    /// </summary>
    public InlineSequence? LabelInlines { get; }
    /// <summary>Creates a hyperlink inline.</summary>
    public LinkInline(string text, string url, string? title, string? linkTarget = null, string? linkRel = null) {
        Text = text ?? string.Empty;
        Url = url ?? string.Empty;
        Title = title;
        LinkTarget = linkTarget;
        LinkRel = linkRel;
    }

    internal LinkInline(InlineSequence label, string url, string? title, string? linkTarget = null, string? linkRel = null)
        : this(InlinePlainText.Extract(label), url, title, linkTarget, linkRel) {
        LabelInlines = label;
    }

    internal void SetMarkdownSyntaxMetadataSpans(
        MarkdownSourceSpan? urlSourceSpan,
        MarkdownSourceSpan? titleSourceSpan,
        MarkdownSourceSpan? htmlTargetSourceSpan = null,
        MarkdownSourceSpan? htmlRelSourceSpan = null) {
        UrlSourceSpan = urlSourceSpan;
        TitleSourceSpan = titleSourceSpan;
        HtmlTargetSourceSpan = htmlTargetSourceSpan;
        HtmlRelSourceSpan = htmlRelSourceSpan;
    }

    internal bool ParsedAsAutolinkWithoutSyntaxTree { get => ReadSourceInformation(ref _parsedAsAutolinkWithoutSyntaxTree); set => WriteSourceInformation(ref _parsedAsAutolinkWithoutSyntaxTree, value); }
    private bool _parsedAsAutolinkWithoutSyntaxTree;

    internal string RenderMarkdown() {
        string? autolinkMarkdown = TryRenderAutolinkMarkdown();
        if (autolinkMarkdown != null) {
            return autolinkMarkdown;
        }

        var sb = new StringBuilder();
        AppendLinkMarkdown(sb);
        return sb.ToString();
    }

    internal void AppendMarkdown(StringBuilder sb) {
        string? autolinkMarkdown = TryRenderAutolinkMarkdown();
        if (autolinkMarkdown != null) {
            sb.Append(autolinkMarkdown);
            return;
        }

        AppendLinkMarkdown(sb);
    }

    private void AppendLinkMarkdown(StringBuilder sb) {
        string title = MarkdownEscaper.FormatOptionalTitle(Title);
        sb.Append('[');
        if (LabelInlines != null) {
            bool wasInLinkLabel = MarkdownEscaper.IsInLinkLabel;
            MarkdownEscaper.IsInLinkLabel = true;
            try {
                LabelInlines.AppendMarkdown(sb);
            } finally {
                MarkdownEscaper.IsInLinkLabel = wasInLinkLabel;
            }
        } else {
            sb.Append(MarkdownEscaper.EscapeLinkText(Text));
        }

        sb.Append("](").Append(MarkdownEscaper.EscapeLinkUrl(Url, hasTitle: title.Length > 0)).Append(title).Append(')');
    }

    /// <summary>Whether the link was read from an address in the text and is written as that address.</summary>
    internal int BareAddressLength => TryRenderAutolinkMarkdown()?.Length ?? 0;

    internal bool IsWrittenAsBareAddress => TryRenderAutolinkMarkdown() is { Length: > 0 } markdown && markdown[0] != '<';

    // An address next to text that reading would take into it, or that stops it from being one.
    internal string RenderDelimitedAddress() {
        // Angle brackets hold a whole address: one with its scheme, or an email.
        bool isWhole = Text.IndexOf(':') > 0
            || (Url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) && string.Equals(Text, Url.Substring("mailto:".Length), StringComparison.Ordinal));
        if (!isWhole || Text.StartsWith("www.", StringComparison.OrdinalIgnoreCase)) {
            var sb = new StringBuilder();
            AppendLinkMarkdown(sb);
            return sb.ToString();
        }

        return "<" + Text + ">";
    }

    private string? TryRenderAutolinkMarkdown() {
        if (!string.IsNullOrEmpty(Title) || LabelInlines != null) {
            return null;
        }

        // Before source capture this reads the semantic parse, which marks autolinks and keeps their
        // markers itself; either way the link writes the same Markdown.
        if (_sourceSpanSlots?[3] == null && !_parsedAsAutolinkWithoutSyntaxTree) {
            return null;
        }

        string? openingMarker = MarkdownInlineMetadataSourceSpans.GetOpeningMarker(this, captureSourceInformation: false);
        string? closingMarker = MarkdownInlineMetadataSourceSpans.GetClosingMarker(this, captureSourceInformation: false);
        string? separatorMarker = MarkdownInlineMetadataSourceSpans.GetSeparatorMarker(this, captureSourceInformation: false);
        if (string.Equals(openingMarker, "<", StringComparison.Ordinal) &&
            string.Equals(closingMarker, ">", StringComparison.Ordinal) &&
            string.IsNullOrEmpty(separatorMarker)) {
            return "<" + Text + ">";
        }

        if (!string.IsNullOrEmpty(openingMarker) ||
            !string.IsNullOrEmpty(closingMarker) ||
            !string.IsNullOrEmpty(separatorMarker)) {
            return null;
        }

        string? autolinkLiteral = MarkdownInlineMetadataSourceSpans.GetAutolinkLiteral(this, captureSourceInformation: false);
        if (!string.IsNullOrEmpty(autolinkLiteral)) {
            return autolinkLiteral;
        }

        if (string.Equals(Text, Url, StringComparison.Ordinal) ||
            (Url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) &&
             string.Equals(Text, Url.Substring("mailto:".Length), StringComparison.Ordinal)) ||
            (Url.StartsWith("tel:", StringComparison.OrdinalIgnoreCase) &&
             string.Equals(Text, Url.Substring("tel:".Length), StringComparison.Ordinal)) ||
            (Url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
             string.Equals(Text, Url.Substring("http://".Length), StringComparison.Ordinal)) ||
            (Url.StartsWith("https://", StringComparison.OrdinalIgnoreCase) &&
             string.Equals(Text, Url.Substring("https://".Length), StringComparison.Ordinal))) {
            return Url.StartsWith("tel:", StringComparison.OrdinalIgnoreCase) ? Url : Text;
        }

        return null;
    }
    internal string RenderHtml() {
        var o = HtmlRenderContext.Options;
        string title = string.IsNullOrEmpty(Title) ? string.Empty : $" title=\"{HtmlTextEncoder.Encode(Title!, o)}\"";
        if (!UrlOriginPolicy.IsAllowedHttpLink(o, Url)) {
            if (LabelInlines != null) return LabelInlines.RenderHtml();
            return HtmlTextEncoder.Encode(Text, o);
        }
        string extra = LinkHtmlAttributes.BuildLinkAttributes(o, Url, LinkTarget, LinkRel);
        if (LabelInlines != null) {
            return $"<a href=\"{HtmlAttributeUrlEncoder.Encode(Url, o)}\"{title}{extra}>{LabelInlines.RenderHtml()}</a>";
        }
        return $"<a href=\"{HtmlAttributeUrlEncoder.Encode(Url, o)}\"{title}{extra}>{HtmlTextEncoder.Encode(Text, o)}</a>";
    }
    internal void AppendHtml(StringBuilder sb) {
        var o = HtmlRenderContext.Options;
        if (!UrlOriginPolicy.IsAllowedHttpLink(o, Url)) {
            if (LabelInlines != null) {
                LabelInlines.AppendHtml(sb);
            } else {
                HtmlTextEncoder.Append(sb, Text, o);
            }

            return;
        }

        sb.Append("<a href=\"").Append(HtmlAttributeUrlEncoder.Encode(Url, o)).Append('"');
        if (!string.IsNullOrEmpty(Title)) {
            sb.Append(" title=\"");
            HtmlTextEncoder.Append(sb, Title, o);
            sb.Append('"');
        }

        sb.Append(LinkHtmlAttributes.BuildLinkAttributes(o, Url, LinkTarget, LinkRel)).Append('>');
        if (LabelInlines != null) {
            LabelInlines.AppendHtml(sb);
        } else {
            HtmlTextEncoder.Append(sb, Text, o);
        }

        sb.Append("</a>");
    }
    string IRenderableMarkdownInline.RenderMarkdown() => RenderMarkdown();
    string IRenderableMarkdownInline.RenderHtml() => RenderHtml();
    void IHtmlAppendableMarkdownInline.AppendHtml(StringBuilder builder) => AppendHtml(builder);
    void IMarkdownAppendableMarkdownInline.AppendMarkdown(StringBuilder builder) => AppendMarkdown(builder);
    void IPlainTextMarkdownInline.AppendPlainText(System.Text.StringBuilder sb) {
        if (LabelInlines != null) {
            InlinePlainText.AppendPlainText(sb, LabelInlines);
            return;
        }

        sb.Append(Text);
    }
    InlineSequence? IInlineContainerMarkdownInline.NestedInlines => LabelInlines;

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (LinkInline)captured;
        UrlSourceSpan = source.UrlSourceSpan;
        TitleSourceSpan = source.TitleSourceSpan;
        HtmlTargetSourceSpan = source.HtmlTargetSourceSpan;
        HtmlRelSourceSpan = source.HtmlRelSourceSpan;
        ParsedAsAutolinkWithoutSyntaxTree = source.ParsedAsAutolinkWithoutSyntaxTree;
    }
}
