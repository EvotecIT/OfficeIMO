namespace OfficeIMO.Markdown;

/// <summary>
/// Docs/Markdown-style callout (admonition) block. Renders using
/// "> [!KIND] Title" followed by indented content lines.
/// </summary>
public sealed class CalloutBlock : MarkdownBlock, IMarkdownBlock, IChildMarkdownBlockContainer, ISyntaxChildrenMarkdownBlock, IOwnedSyntaxChildrenMarkdownBlock, ISyntaxMarkdownBlock {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Admonition kind, e.g., info, warning, success.</summary>
    public string Kind { get; }
    /// <summary>Source span for the opening callout marker (<c>[!</c>) when parsed from markdown.</summary>
    public MarkdownSourceSpan? OpeningMarkerSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 4, value); }
    /// <summary>Source span for the callout kind token when parsed from markdown.</summary>
    public MarkdownSourceSpan? KindSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 4, value); }
    /// <summary>Source span for the closing callout marker (<c>]</c>) when parsed from markdown.</summary>
    public MarkdownSourceSpan? ClosingMarkerSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 2); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 2, 4, value); }
    /// <summary>Source span for the explicit callout title when parsed from markdown.</summary>
    public MarkdownSourceSpan? TitleSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 3); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 3, 4, value); }
    private readonly string _fallbackBody;
    private readonly string? _fallbackBodyProjection;
    private readonly IReadOnlyList<IMarkdownBlock> _childBlocks;
    /// <summary>Callout title displayed inline with the marker.</summary>
    public string Title => InlinePlainText.Extract(TitleInlines);
    /// <summary>Parsed inline title content when available.</summary>
    public InlineSequence TitleInlines { get; }
    /// <summary>Callout body text (can include multiple lines). Structured callouts derive this from child blocks; legacy plain-text bodies preserve the original text.</summary>
    public string Body {
        get {
            if (string.IsNullOrEmpty(_fallbackBody)) {
                return RenderBlocksAsBody(_childBlocks);
            }

            var projectedBody = RenderBlocksAsBody(_childBlocks);
            return string.Equals(projectedBody, _fallbackBodyProjection, StringComparison.Ordinal)
                ? _fallbackBody
                : projectedBody;
        }
    }
    /// <summary>
    /// Parsed body blocks when the callout is created by the reader.
    /// This exposes callout content as owned child blocks for AST-style consumers.
    /// </summary>
    public IReadOnlyList<IMarkdownBlock> ChildBlocks => _childBlocks;

    /// <summary>
    /// Optional parsed body blocks. When present (produced by <see cref="MarkdownReader"/>),
    /// HTML/Markdown rendering uses these blocks instead of the raw <see cref="Body"/> string.
    /// </summary>
    internal IReadOnlyList<MarkdownSyntaxNode>? SyntaxChildren { get => ReadSourceInformation(ref field); private set => WriteSourceInformation(ref field, value); }

    /// <summary>Creates a callout with the specified kind, title and body.</summary>
    public CalloutBlock(string kind, string title, string body)
        : this(kind, new InlineSequence().Text(title ?? string.Empty), body) {
    }

    /// <summary>
    /// Creates a callout with structured body blocks.
    /// Prefer this overload when the body contains lists, code blocks, tables, or other nested markdown structure.
    /// </summary>
    public CalloutBlock(string kind, string title, IEnumerable<IMarkdownBlock> children)
        : this(kind, new InlineSequence().Text(title ?? string.Empty), CopyChildren(children), syntaxChildren: null) {
    }

    /// <summary>
    /// Creates a callout with structured title inlines and structured body blocks.
    /// This is the canonical semantic shape used by parsed callouts.
    /// </summary>
    public CalloutBlock(string kind, InlineSequence titleInlines, IEnumerable<IMarkdownBlock> children)
        : this(kind, titleInlines, CopyChildren(children), syntaxChildren: null) {
    }

    internal CalloutBlock(string kind, InlineSequence titleInlines, string body) {
        Kind = (kind ?? "info").Trim();
        TitleInlines = titleInlines ?? new InlineSequence();
        _fallbackBody = body ?? string.Empty;
        _childBlocks = CreatePlainTextBodyBlocks(body);
        _fallbackBodyProjection = RenderBlocksAsBody(_childBlocks);
    }

    internal CalloutBlock(string kind, string title, IReadOnlyList<IMarkdownBlock> children, IReadOnlyList<MarkdownSyntaxNode>? syntaxChildren = null)
        : this(kind, new InlineSequence().Text(title ?? string.Empty), children, syntaxChildren) {
    }

    internal CalloutBlock(string kind, InlineSequence titleInlines, IReadOnlyList<IMarkdownBlock> children, IReadOnlyList<MarkdownSyntaxNode>? syntaxChildren = null)
        : this(kind, titleInlines, children, fallbackBody: string.Empty, syntaxChildren) {
    }

    private CalloutBlock(string kind, InlineSequence titleInlines, IReadOnlyList<IMarkdownBlock> children, string fallbackBody, IReadOnlyList<MarkdownSyntaxNode>? syntaxChildren = null) {
        Kind = (kind ?? "info").Trim();
        TitleInlines = titleInlines ?? new InlineSequence();
        _fallbackBody = fallbackBody ?? string.Empty;
        _fallbackBodyProjection = null;
        _childBlocks = CopyChildren(children);
        SyntaxChildren = syntaxChildren;
    }

    /// <inheritdoc />
    string IMarkdownBlock.RenderMarkdown() {
        string tag = Kind.ToUpperInvariant();
        StringBuilder sb = new StringBuilder();
        var standaloneAttributes = MarkdownAttributeBlockRenderer.RenderInlineTrailing(Attributes);
        if (!string.IsNullOrEmpty(standaloneAttributes)) {
            sb.AppendLine(standaloneAttributes);
        }
        var titleMarkdown = TitleInlines.RenderMarkdown();
        if (string.IsNullOrWhiteSpace(titleMarkdown)) sb.AppendLine($"> [!{tag}]");
        else sb.AppendLine($"> [!{tag}] {titleMarkdown}");
        string bodyMarkdown;
        if (ChildBlocks.Count > 0) {
            var inner = new StringBuilder();
            for (int i = 0; i < ChildBlocks.Count; i++) {
                if (ChildBlocks[i] == null) continue;
                var rendered = MarkdownBlockRenderDispatcher.RenderMarkdownAfter(i > 0 ? ChildBlocks[i - 1] : null, ChildBlocks[i]);
                if (string.IsNullOrEmpty(rendered)) continue;
                if (inner.Length > 0) {
                    inner.AppendLine();
                    inner.AppendLine();
                }

                inner.Append(rendered.TrimEnd());
            }
            bodyMarkdown = inner.ToString().TrimEnd();
        } else {
            bodyMarkdown = Body ?? string.Empty;
        }
        foreach (string line in bodyMarkdown.Replace("\r\n", "\n").Split('\n')) {
            sb.AppendLine(line.Length == 0 ? ">" : ("> " + line));
        }
        return sb.ToString().TrimEnd();
    }

    /// <inheritdoc />
    string IMarkdownBlock.RenderHtml() {
        var titleMarkdown = TitleInlines.RenderMarkdown();
        var hasTitleInlines = !string.IsNullOrWhiteSpace(titleMarkdown);
        var titleText = hasTitleInlines ? TitleInlines.RenderHtml() : HtmlTextEncoder.Encode(FormatTitleFromKind(Kind), HtmlRenderContext.Options);
        var hasVisibleTitle = hasTitleInlines || !string.IsNullOrWhiteSpace(FormatTitleFromKind(Kind));

        var sb = new StringBuilder();
        sb.Append("<blockquote")
            .Append(MarkdownHtmlAttributes.Render(
                Attributes,
                HtmlRenderContext.Options,
                additionalClasses: new[] { "callout", Kind },
                additionalClassesFirst: true))
            .Append(" data-omd-callout-title-explicit=\"")
            .Append(hasTitleInlines ? "true" : "false")
            .Append("\">");
        if (hasVisibleTitle) {
            sb.Append("<p><strong>").Append(titleText).Append("</strong></p>");
        }

        if (ChildBlocks.Count > 0) {
            for (int i = 0; i < ChildBlocks.Count; i++) {
                if (ChildBlocks[i] == null) continue;
                sb.Append(MarkdownBlockRenderDispatcher.RenderHtml(ChildBlocks[i]));
            }
        } else {
            // Plain text body (builder-created callouts).
            var body = (Body ?? string.Empty).Replace("\r\n", "\n");
            var lines = body.Split('\n');
            sb.Append("<p>");
            for (int i = 0; i < lines.Length; i++) {
                if (i > 0) sb.Append("<br/>");
                sb.Append(HtmlTextEncoder.Encode(lines[i], HtmlRenderContext.Options));
            }
            sb.Append("</p>");
        }

        sb.Append("</blockquote>");
        return sb.ToString();
    }

    private static IReadOnlyList<IMarkdownBlock> CopyChildren(IEnumerable<IMarkdownBlock>? children) {
        if (children is IReadOnlyList<IMarkdownBlock> readOnlyChildren) {
            return CopyChildren(readOnlyChildren);
        }

        if (children == null) {
            return Array.Empty<IMarkdownBlock>();
        }

        return children.Where(child => child != null).ToArray();
    }

    private static IReadOnlyList<IMarkdownBlock> CopyChildren(IReadOnlyList<IMarkdownBlock>? children) {
        if (children == null || children.Count == 0) {
            return Array.Empty<IMarkdownBlock>();
        }

        var copy = new IMarkdownBlock[children.Count];
        for (int i = 0; i < children.Count; i++) {
            copy[i] = children[i];
        }

        return copy;
    }

    private static IReadOnlyList<IMarkdownBlock> CreatePlainTextBodyBlocks(string? body) {
        if (string.IsNullOrEmpty(body)) {
            return Array.Empty<IMarkdownBlock>();
        }

        var inlines = new InlineSequence { AutoSpacing = false };
        var bodyText = body!;
        var normalized = bodyText.Replace("\r\n", "\n").Replace('\r', '\n');
        var lines = normalized.Split('\n');
        for (int i = 0; i < lines.Length; i++) {
            if (i > 0) {
                inlines.HardBreak();
            }

            if (lines[i].Length > 0) {
                inlines.Text(lines[i]);
            }
        }

        return new IMarkdownBlock[] { new ParagraphBlock(inlines) };
    }

    private static string RenderBlocksAsBody(IReadOnlyList<IMarkdownBlock> blocks) {
        if (blocks == null || blocks.Count == 0) {
            return string.Empty;
        }

        var sb = new StringBuilder();
        for (int i = 0; i < blocks.Count; i++) {
            if (blocks[i] == null) {
                continue;
            }

            if (sb.Length > 0) {
                sb.Append("\n\n");
            }

            sb.Append((blocks[i].RenderMarkdown() ?? string.Empty)
                .Replace("\r\n", "\n")
                .Replace('\r', '\n')
                .TrimEnd());
        }

        return sb.ToString();
    }

    private static string FormatTitleFromKind(string kind) {
        if (string.IsNullOrWhiteSpace(kind)) return string.Empty;
        var t = kind.Trim();
        if (t.Length == 0) return string.Empty;
        if (t.Length == 1) return t.ToUpperInvariant();
        return char.ToUpperInvariant(t[0]) + t.Substring(1).ToLowerInvariant();
    }

    IReadOnlyList<MarkdownSyntaxNode>? ISyntaxChildrenMarkdownBlock.ProvidedSyntaxChildren => SyntaxChildren;

    IReadOnlyList<MarkdownSyntaxNode> IOwnedSyntaxChildrenMarkdownBlock.BuildOwnedSyntaxChildren() {
        return MarkdownBlockSyntaxBuilder.BuildCanonicalChildSyntaxNodes(SyntaxChildren, ChildBlocks);
    }

    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) {
        var calloutTitleMarkdown = TitleInlines.RenderMarkdown();
        OpeningMarkerSourceSpan = GetCalloutOpeningMarkerSpan(span);
        KindSourceSpan = GetCalloutKindSpan(span);
        ClosingMarkerSourceSpan = GetCalloutClosingMarkerSpan(span);
        var children = new List<MarkdownSyntaxNode>();
        if (OpeningMarkerSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.CalloutOpeningMarker,
                OpeningMarkerSourceSpan,
                "[!"));
        }

        children.Add(new MarkdownSyntaxNode(
            MarkdownSyntaxKind.CalloutKind,
            KindSourceSpan,
            Kind));

        if (ClosingMarkerSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.CalloutClosingMarker,
                ClosingMarkerSourceSpan,
                "]"));
        }

        if (!string.IsNullOrWhiteSpace(calloutTitleMarkdown)) {
            TitleSourceSpan = TitleInlines.SourceSpan;
            children.Add(MarkdownBlockSyntaxBuilder.BuildInlineContainerNode(
                MarkdownSyntaxKind.CalloutTitle,
                TitleInlines,
                TitleSourceSpan,
                calloutTitleMarkdown));
        } else {
            TitleSourceSpan = null;
        }

        var bodyChildren = ((IOwnedSyntaxChildrenMarkdownBlock)this).BuildOwnedSyntaxChildren();
        for (int i = 0; i < bodyChildren.Count; i++) {
            children.Add(bodyChildren[i]);
        }

        return new MarkdownSyntaxNode(
            MarkdownSyntaxKind.Callout,
            span,
            string.IsNullOrWhiteSpace(calloutTitleMarkdown) ? Kind : Kind + ":" + calloutTitleMarkdown,
            children,
            this);
    }

    private MarkdownSourceSpan? GetCalloutOpeningMarkerSpan(MarkdownSourceSpan? calloutSpan) {
        if (!calloutSpan.HasValue || !calloutSpan.Value.StartColumn.HasValue) {
            return null;
        }

        var startColumn = calloutSpan.Value.StartColumn.Value + 2;
        return new MarkdownSourceSpan(
            calloutSpan.Value.StartLine,
            startColumn,
            calloutSpan.Value.StartLine,
            startColumn + 1);
    }

    private MarkdownSourceSpan? GetCalloutKindSpan(MarkdownSourceSpan? calloutSpan) {
        if (!calloutSpan.HasValue || string.IsNullOrWhiteSpace(Kind)) {
            return null;
        }

        var startColumn = calloutSpan.Value.StartColumn;
        if (!startColumn.HasValue) {
            return null;
        }

        return new MarkdownSourceSpan(
            calloutSpan.Value.StartLine,
            startColumn.Value + 4,
            calloutSpan.Value.StartLine,
            startColumn.Value + 3 + Kind.Length);
    }

    private MarkdownSourceSpan? GetCalloutClosingMarkerSpan(MarkdownSourceSpan? calloutSpan) {
        if (!calloutSpan.HasValue || string.IsNullOrWhiteSpace(Kind)) {
            return null;
        }

        var startColumn = calloutSpan.Value.StartColumn;
        if (!startColumn.HasValue) {
            return null;
        }

        var markerColumn = startColumn.Value + 4 + Kind.Length;
        return new MarkdownSourceSpan(
            calloutSpan.Value.StartLine,
            markerColumn,
            calloutSpan.Value.StartLine,
            markerColumn);
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (CalloutBlock)captured;
        OpeningMarkerSourceSpan = source.OpeningMarkerSourceSpan;
        KindSourceSpan = source.KindSourceSpan;
        ClosingMarkerSourceSpan = source.ClosingMarkerSourceSpan;
        TitleSourceSpan = source.TitleSourceSpan;
        SyntaxChildren = map.Retarget(source.SyntaxChildren);
    }
}
