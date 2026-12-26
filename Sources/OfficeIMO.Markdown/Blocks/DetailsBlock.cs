namespace OfficeIMO.Markdown;

/// <summary>
/// Collapsible disclosure block with an optional summary and nested content.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class DetailsBlock : MarkdownBlock, IMarkdownBlock, IChildMarkdownBlockContainer, ISyntaxChildrenMarkdownBlock, IOwnedSyntaxChildrenMarkdownBlock, ISyntaxMarkdownBlock {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Optional summary displayed in the disclosure header.</summary>
    public SummaryBlock? Summary {
        get;
        set {
            if (ReferenceEquals(field, value)) return;
            SummaryBlock? previous = field;
            field = value;
            MarkdownObjectTreeBinder.ReplaceSummary(this, previous);
        }
    }

    /// <summary>Nested blocks rendered inside the details body. Use <see cref="AddChildBlock"/> and <see cref="RemoveChildBlock"/> to change them.</summary>
    public IReadOnlyList<IMarkdownBlock> ChildBlocks => ChildBlockList;
    internal List<IMarkdownBlock> ChildBlockList { get; } = new List<IMarkdownBlock>();

    /// <summary>Adds a block to the details body, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public IMarkdownBlock AddChildBlock(IMarkdownBlock block, int? index = null) =>
        MarkdownObjectTreeBinder.AddChildBlock(this, ChildBlockList, block, index);

    /// <summary>Removes a block from the details body.</summary>
    /// <returns><c>true</c> when the block was part of the details body.</returns>
    public bool RemoveChildBlock(IMarkdownBlock block) =>
        MarkdownObjectTreeBinder.RemoveChildBlock(this, ChildBlockList, block);
    /// <summary>Nested syntax nodes captured during parsing, when available.</summary>
    internal IReadOnlyList<MarkdownSyntaxNode>? SyntaxChildren { get => ReadSourceInformation(ref field); set => WriteSourceInformation(ref field, value); }

    /// <summary>Whether to emit a blank line between the summary and the first child block.</summary>
    public bool InsertBlankLineAfterSummary { get; set; } = true;

    /// <summary>Whether to emit a blank line before the closing tag.</summary>
    public bool InsertBlankLineBeforeClosing { get; set; }

    /// <summary>Whether the details element is initially expanded.</summary>
    public bool Open { get; set; }

    /// <summary>Exact source opening tag for parsed details blocks, when available.</summary>
    public string? OpeningTag { get; internal set; }

    /// <summary>Exact source closing tag for parsed details blocks, when available.</summary>
    public string? ClosingTag { get; internal set; }

    /// <summary>Source span for the parsed details opening tag, when available.</summary>
    public MarkdownSourceSpan? OpeningTagSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 2, value); }

    /// <summary>Source span for the parsed details closing tag, when available.</summary>
    public MarkdownSourceSpan? ClosingTagSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 2, value); }

    /// <summary>Creates an empty details block.</summary>
    public DetailsBlock() {
    }

    /// <summary>Creates a details block with a summary and children.</summary>
    public DetailsBlock(SummaryBlock? summary, System.Collections.Generic.IEnumerable<IMarkdownBlock>? children = null, bool open = false) {
        Summary = summary;
        Open = open;
        if (children != null) ChildBlockList.AddRange(children);
    }

    internal void ClearSyntaxCache() {
        SyntaxChildren = null;
    }

    string IMarkdownBlock.RenderMarkdown() => Render(renderHtmlChildren: false);
    string IMarkdownBlock.RenderHtml() => Render(renderHtmlChildren: true);

    private string Render(bool renderHtmlChildren) {
        var sb = new System.Text.StringBuilder();
        const string NewLine = "\n";
        if (!renderHtmlChildren) {
            var standaloneAttributes = MarkdownAttributeBlockRenderer.RenderInlineTrailing(Attributes);
            if (!string.IsNullOrEmpty(standaloneAttributes)) {
                sb.Append(standaloneAttributes).Append(NewLine);
            }
        }

        sb.Append("<details");
        if (renderHtmlChildren) {
            sb.Append(MarkdownHtmlAttributes.Render(Attributes, HtmlRenderContext.Options));
        }
        if (Open) sb.Append(" open");
        sb.Append('>');

        if (Summary != null) {
            sb.Append(NewLine);
            sb.Append(renderHtmlChildren
                ? MarkdownBlockRenderDispatcher.RenderHtml(Summary)
                : MarkdownBlockRenderDispatcher.RenderMarkdown(Summary));
        }

        if (ChildBlocks.Count > 0) {
            sb.Append(NewLine);
            for (int i = 0; i < ChildBlocks.Count; i++) {
                if (i == 0) {
                    if (Summary != null && InsertBlankLineAfterSummary) sb.Append(NewLine);
                } else {
                    sb.Append(NewLine).Append(NewLine);
                }
                var rendered = renderHtmlChildren
                    ? MarkdownBlockRenderDispatcher.RenderHtml(ChildBlocks[i])
                    : MarkdownBlockRenderDispatcher.RenderMarkdownAfter(i > 0 ? ChildBlocks[i - 1] : null, ChildBlocks[i]);
                sb.Append(rendered);
            }
        }

        sb.Append(NewLine);
        if (InsertBlankLineBeforeClosing && (ChildBlocks.Count > 0 || Summary != null)) sb.Append(NewLine);
        sb.Append("</details>");
        return sb.ToString();
    }

    IReadOnlyList<IMarkdownBlock> IChildMarkdownBlockContainer.ChildBlocks => ChildBlocks;
    IReadOnlyList<MarkdownSyntaxNode>? ISyntaxChildrenMarkdownBlock.ProvidedSyntaxChildren => SyntaxChildren;

    IReadOnlyList<MarkdownSyntaxNode> IOwnedSyntaxChildrenMarkdownBlock.BuildOwnedSyntaxChildren() {
        var nodes = new List<MarkdownSyntaxNode>();
        if (OpeningTagSourceSpan.HasValue) {
            nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.DetailsOpeningTag, OpeningTagSourceSpan, OpeningTag));
        }

        if (Summary != null) {
            nodes.Add(MarkdownBlockSyntaxBuilder.BuildBlock(Summary));
        }

        var bodyChildren = MarkdownBlockSyntaxBuilder.BuildCanonicalChildSyntaxNodes(SyntaxChildren, ChildBlocks);
        for (int i = 0; i < bodyChildren.Count; i++) {
            nodes.Add(bodyChildren[i]);
        }

        if (ClosingTagSourceSpan.HasValue) {
            nodes.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.DetailsClosingTag, ClosingTagSourceSpan, ClosingTag));
        }

        return nodes;
    }

    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) =>
        new MarkdownSyntaxNode(MarkdownSyntaxKind.Details, span, Open ? "open" : null, ((IOwnedSyntaxChildrenMarkdownBlock)this).BuildOwnedSyntaxChildren(), this);

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (DetailsBlock)captured;
        OpeningTagSourceSpan = source.OpeningTagSourceSpan;
        ClosingTagSourceSpan = source.ClosingTagSourceSpan;
        SyntaxChildren = map.Retarget(source.SyntaxChildren);
    }
}

/// <summary>
/// Summary header for a <see cref="DetailsBlock"/>.
/// </summary>
public sealed class SummaryBlock : MarkdownBlock, IMarkdownBlock, IInlineSyntaxMarkdownBlock, ISyntaxMarkdownBlock {
    // Source spans of this object, set only by a parse that captures source information.
    private MarkdownSourceSpan?[]? _sourceSpanSlots;

    /// <summary>Inline content inside the &lt;summary&gt; element.</summary>
    public InlineSequence Inlines { get; }
    internal MarkdownSourceSpan? SyntaxSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 0); set => WriteSourceSpanSlot(ref _sourceSpanSlots, 0, 4, value); }
    /// <summary>Exact source opening tag for a parsed summary element, when available.</summary>
    public string? OpeningTag { get; internal set; }
    /// <summary>Exact source closing tag for a parsed summary element, when available.</summary>
    public string? ClosingTag { get; internal set; }
    /// <summary>Exact source text between the parsed summary tags, when available.</summary>
    public string? SourceText { get; internal set; }
    /// <summary>Source span for the parsed summary opening tag, when available.</summary>
    public MarkdownSourceSpan? OpeningTagSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 1); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 1, 4, value); }
    /// <summary>Source span for the parsed summary text, when available.</summary>
    public MarkdownSourceSpan? TextSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 2); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 2, 4, value); }
    /// <summary>Source span for the parsed summary closing tag, when available.</summary>
    public MarkdownSourceSpan? ClosingTagSourceSpan { get => ReadSourceSpanSlot(ref _sourceSpanSlots, 3); internal set => WriteSourceSpanSlot(ref _sourceSpanSlots, 3, 4, value); }

    /// <summary>Create a summary block from an inline sequence.</summary>
    public SummaryBlock(InlineSequence inlines) {
        Inlines = inlines ?? new InlineSequence();
    }

    /// <summary>Create a summary block with plain text.</summary>
    public SummaryBlock(string? text) {
        Inlines = new InlineSequence().Text(text ?? string.Empty);
    }

    string IMarkdownBlock.RenderMarkdown() => $"<summary>{Inlines.RenderMarkdown()}</summary>";
    string IMarkdownBlock.RenderHtml() => $"<summary>{Inlines.RenderHtml()}</summary>";
    InlineSequence IInlineSyntaxMarkdownBlock.SyntaxInlines => Inlines;
    MarkdownSyntaxKind IInlineSyntaxMarkdownBlock.SyntaxKind => MarkdownSyntaxKind.Summary;
    MarkdownSourceSpan? IInlineSyntaxMarkdownBlock.ProvidedSyntaxSpan => SyntaxSpan;
    MarkdownSyntaxNode ISyntaxMarkdownBlock.BuildSyntaxNode(MarkdownSourceSpan? span) {
        var inlineChildren = MarkdownInlineSyntaxBuilder.BuildChildren(Inlines);
        var children = new List<MarkdownSyntaxNode>();
        if (OpeningTagSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.SummaryOpeningTag, OpeningTagSourceSpan, OpeningTag));
        }

        if (TextSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(
                MarkdownSyntaxKind.SummaryText,
                TextSourceSpan,
                SourceText ?? Inlines.RenderMarkdown(),
                inlineChildren,
                Inlines));
        } else {
            for (int i = 0; i < inlineChildren.Count; i++) {
                children.Add(inlineChildren[i]);
            }
        }

        if (ClosingTagSourceSpan.HasValue) {
            children.Add(new MarkdownSyntaxNode(MarkdownSyntaxKind.SummaryClosingTag, ClosingTagSourceSpan, ClosingTag));
        }

        return new MarkdownSyntaxNode(
            MarkdownSyntaxKind.Summary,
            span ?? SyntaxSpan ?? MarkdownBlockSyntaxBuilder.GetAggregateSpan(children),
            Inlines.RenderMarkdown(),
            children,
            this);
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (SummaryBlock)captured;
        SyntaxSpan = source.SyntaxSpan;
        OpeningTagSourceSpan = source.OpeningTagSourceSpan;
        TextSourceSpan = source.TextSourceSpan;
        ClosingTagSourceSpan = source.ClosingTagSourceSpan;
    }
}
