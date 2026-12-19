namespace OfficeIMO.Markdown;

/// <summary>
/// Represents an HTML comment preserved as a top-level Markdown block.
/// </summary>
public sealed class HtmlCommentBlock : MarkdownBlock, IMarkdownBlock, ISyntaxMarkdownBlock {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Gets the raw HTML comment text, including the comment delimiters.</summary>
    public string Comment { get; }
    /// <summary>Source span for the opening <c>&lt;!--</c> marker when available.</summary>
    public MarkdownSourceSpan? OpeningMarkerSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 3, value); }
    /// <summary>Source span for the comment body when available.</summary>
    public MarkdownSourceSpan? BodySourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 3, value); }
    /// <summary>Source span for the closing <c>--&gt;</c> marker when available.</summary>
    public MarkdownSourceSpan? ClosingMarkerSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 2); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 2, 3, value); }

    /// <summary>Initializes a new instance of the <see cref="HtmlCommentBlock"/> class.</summary>
    /// <param name="comment">HTML comment content to preserve verbatim.</param>
    public HtmlCommentBlock(string comment) {
        Comment = comment ?? string.Empty;
    }

    string IMarkdownBlock.RenderMarkdown() => Comment;

    string IMarkdownBlock.RenderHtml() {
        var o = HtmlRenderContext.Options;
        var handling = o?.RawHtmlHandling ?? MarkdownRawHtmlHandling.Allow;
        string rendered = handling switch {
            MarkdownRawHtmlHandling.Allow => Comment,
            MarkdownRawHtmlHandling.Escape => "<pre class=\"md-raw-html\"><code>" + HtmlTextEncoder.Encode(Comment, o) + "</code></pre>",
            MarkdownRawHtmlHandling.Sanitize => RawHtmlSanitizer.Sanitize(Comment, o),
            _ => string.Empty
        };
        o?.RecordRawHtmlChange(Comment, rendered, "HtmlCommentBlock");
        return rendered;
    }

    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) {
        var commentParts = GetCommentParts();
        if (!commentParts.IsValid) {
            OpeningMarkerSourceSpan = null;
            BodySourceSpan = null;
            ClosingMarkerSourceSpan = null;
            return new MarkdownSyntaxNode(MarkdownSyntaxKind.HtmlComment, span, Comment, associatedObject: this);
        }

        var children = new List<MarkdownSyntaxNode>();

        if (!OpeningMarkerSourceSpan.HasValue || (span.HasValue && !span.Value.Contains(OpeningMarkerSourceSpan.Value))) {
            OpeningMarkerSourceSpan = HtmlBlockSourceSpanHelpers.GetSourceSpan(Comment, span, commentParts.OpeningStartIndex, commentParts.OpeningEndIndex);
        }

        if (!BodySourceSpan.HasValue || (span.HasValue && !span.Value.Contains(BodySourceSpan.Value))) {
            BodySourceSpan = commentParts.HasBody
                ? HtmlBlockSourceSpanHelpers.GetSourceSpan(Comment, span, commentParts.BodyStartIndex, commentParts.BodyEndIndex)
                : null;
        }

        if (!ClosingMarkerSourceSpan.HasValue || (span.HasValue && !span.Value.Contains(ClosingMarkerSourceSpan.Value))) {
            ClosingMarkerSourceSpan = HtmlBlockSourceSpanHelpers.GetSourceSpan(Comment, span, commentParts.ClosingStartIndex, commentParts.ClosingEndIndex);
        }

        if (OpeningMarkerSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.HtmlCommentOpeningMarker,
                OpeningMarkerSourceSpan,
                "<!--"));
        }

        if (BodySourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.HtmlCommentBody,
                BodySourceSpan,
                GetCommentBodyText(commentParts)));
        }

        if (ClosingMarkerSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.HtmlCommentClosingMarker,
                ClosingMarkerSourceSpan,
                "-->"));
        }

        return new MarkdownSyntaxNode(MarkdownSyntaxKind.HtmlComment, span, Comment, children, this);
    }

    private CommentParts GetCommentParts() {
        var openingStart = Comment.IndexOf("<!--", StringComparison.Ordinal);
        var closingStart = Comment.LastIndexOf("-->", StringComparison.Ordinal);
        if (openingStart < 0 || closingStart < openingStart + 4) {
            return default;
        }

        var bodyStart = openingStart + 4;
        var bodyEnd = closingStart - 1;

        while (bodyStart <= bodyEnd && Comment[bodyStart] == '\n') {
            bodyStart++;
        }

        while (bodyEnd >= bodyStart && Comment[bodyEnd] == '\n') {
            bodyEnd--;
        }

        return new CommentParts(
            openingStart,
            openingStart + 3,
            bodyStart,
            bodyEnd,
            closingStart,
            closingStart + 2);
    }

    private string GetCommentBodyText(CommentParts parts) {
        if (!parts.HasBody) {
            return string.Empty;
        }

        return Comment.Substring(parts.BodyStartIndex, parts.BodyEndIndex - parts.BodyStartIndex + 1);
    }

    private readonly struct CommentParts {
        internal CommentParts(int openingStartIndex, int openingEndIndex, int bodyStartIndex, int bodyEndIndex, int closingStartIndex, int closingEndIndex) {
            OpeningStartIndex = openingStartIndex;
            OpeningEndIndex = openingEndIndex;
            BodyStartIndex = bodyStartIndex;
            BodyEndIndex = bodyEndIndex;
            ClosingStartIndex = closingStartIndex;
            ClosingEndIndex = closingEndIndex;
            IsValid = true;
        }

        internal int OpeningStartIndex { get; }
        internal int OpeningEndIndex { get; }
        internal int BodyStartIndex { get; }
        internal int BodyEndIndex { get; }
        internal int ClosingStartIndex { get; }
        internal int ClosingEndIndex { get; }
        internal bool IsValid { get; }
        internal bool HasBody => BodyStartIndex >= 0 && BodyEndIndex >= BodyStartIndex;
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (HtmlCommentBlock)captured;
        OpeningMarkerSourceSpan = source.OpeningMarkerSourceSpan;
        BodySourceSpan = source.BodySourceSpan;
        ClosingMarkerSourceSpan = source.ClosingMarkerSourceSpan;
    }
}
