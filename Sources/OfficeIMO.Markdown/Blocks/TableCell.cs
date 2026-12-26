using System.Text;

namespace OfficeIMO.Markdown;

/// <summary>
/// Typed table cell containing one or more markdown blocks.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class TableCell : MarkdownObject, IChildMarkdownBlockContainer, ISyntaxChildrenMarkdownBlock, IOwnedSyntaxChildrenMarkdownBlock {
    private int _columnSpan = 1;
    private int _rowSpan = 1;

    /// <summary>Structured child blocks owned by this table cell. Use <see cref="AddChildBlock"/> and <see cref="RemoveChildBlock"/> to change them.</summary>
    public IReadOnlyList<IMarkdownBlock> ChildBlocks => ChildBlockList;
    internal List<IMarkdownBlock> ChildBlockList { get; }
    /// <summary>Owned syntax nodes for the structured cell body.</summary>
    internal IReadOnlyList<MarkdownSyntaxNode>? SyntaxChildren { get => ReadSourceInformation(ref field); set => WriteSourceInformation(ref field, value); }
    /// <summary>Whether this cell belongs to the header row.</summary>
    public bool IsHeader { get; internal set; }
    /// <summary>Zero-based data-row index for body cells; <c>-1</c> for header cells.</summary>
    public int RowIndex { get; internal set; } = -1;
    /// <summary>Zero-based column index within the row.</summary>
    public int ColumnIndex { get; internal set; } = -1;
    /// <summary>Optional cell-level horizontal alignment override.</summary>
    public OfficeAlignment? Alignment { get; set; } = null;
    /// <summary>Optional cell fill color.</summary>
    public OfficeColor? FillColor { get; set; }
    /// <summary>Optional cell text color.</summary>
    public OfficeColor? TextColor { get; set; }
    /// <summary>Whether cell text should be rendered with bold emphasis.</summary>
    public bool Bold { get; set; }
    /// <summary>Whether cell text should be rendered with italic emphasis.</summary>
    public bool Italic { get; set; }
    /// <summary>Whether cell text should be rendered with underline decoration.</summary>
    public bool Underline { get; set; }
    /// <summary>Whether cell text should be rendered with strikethrough decoration.</summary>
    public bool Strikethrough { get; set; }
    /// <summary>Number of logical table columns covered by this cell.</summary>
    public int ColumnSpan {
        get => _columnSpan;
        set {
            if (value < 1) {
                throw new ArgumentOutOfRangeException(nameof(value), "Table cell column span must be at least 1.");
            }

            _columnSpan = value;
        }
    }
    /// <summary>Number of logical table rows covered by this cell.</summary>
    public int RowSpan {
        get => _rowSpan;
        set {
            if (value < 1) {
                throw new ArgumentOutOfRangeException(nameof(value), "Table cell row span must be at least 1.");
            }

            _rowSpan = value;
        }
    }
    /// <summary>Creates a typed table cell.</summary>
    public TableCell(IEnumerable<IMarkdownBlock>? blocks = null) {
        ChildBlockList = new List<IMarkdownBlock>();
        if (blocks == null) {
            return;
        }

        foreach (var block in blocks) {
            if (block != null) {
                ChildBlockList.Add(block);
            }
        }
    }

    // A parsed cell is usually one paragraph, so the list starts with room for just that block.
    internal TableCell(IMarkdownBlock block) {
        ChildBlockList = new List<IMarkdownBlock>(1) { block };
    }

    /// <summary>Markdown representation of the full cell body.</summary>
    public string Markdown => RenderMarkdown();

    internal string RenderMarkdown() {
        if (ChildBlocks.Count == 0) {
            return string.Empty;
        }

        if (ChildBlocks.Count == 1 && ChildBlocks[0] is ParagraphBlock paragraph) {
            string markdown = paragraph.Inlines.RenderMarkdown();
            return StartsWithLiteralText(paragraph) ? MarkdownEscaper.EscapeParagraphStart(markdown) : markdown;
        }

        var sb = new StringBuilder();
        for (int i = 0; i < ChildBlocks.Count; i++) {
            var rendered = MarkdownBlockRenderDispatcher.RenderMarkdown(ChildBlocks[i]);
            if (string.IsNullOrEmpty(rendered)) {
                continue;
            }

            if (sb.Length > 0) {
                sb.Append("\n\n");
            }

            sb.Append(rendered);
        }

        return sb.ToString();
    }

    // Cells may hold blocks, so converted text that looks like one is escaped.
    private static bool StartsWithLiteralText(ParagraphBlock paragraph) =>
        paragraph.Inlines.NodeCount > 0 && paragraph.Inlines.NodeAt(0) is MarkdownTextRun { IsLiteral: true };

    internal void AppendMarkdown(StringBuilder sb) {
        if (ChildBlocks.Count == 1 && ChildBlocks[0] is ParagraphBlock paragraph && !StartsWithLiteralText(paragraph)) {
            paragraph.Inlines.AppendMarkdown(sb);
        } else {
            sb.Append(RenderMarkdown());
        }
    }

    internal string RenderHtml() {
        if (ChildBlocks.Count == 0) {
            return string.Empty;
        }

        if (ChildBlocks.Count == 1 && ChildBlocks[0] is ParagraphBlock paragraph) {
            var rendered = paragraph.Inlines.RenderHtml();
            return rendered.Contains('\n') ? rendered.Replace("\n", "<br/>") : rendered;
        }

        var sb = new StringBuilder();
        for (int i = 0; i < ChildBlocks.Count; i++) {
            sb.Append(MarkdownBlockRenderDispatcher.RenderHtml(ChildBlocks[i]));
        }

        return sb.ToString();
    }

    /// <summary>Appends what <see cref="RenderHtml"/> returns.</summary>
    internal void AppendHtml(StringBuilder sb) {
        if (ChildBlocks.Count == 1 && ChildBlocks[0] is ParagraphBlock paragraph) {
            int start = sb.Length;
            paragraph.Inlines.AppendHtml(sb);
            sb.Replace("\n", "<br/>", start, sb.Length - start);
            return;
        }

        for (int i = 0; i < ChildBlocks.Count; i++) {
            sb.Append(MarkdownBlockRenderDispatcher.RenderHtml(ChildBlocks[i]));
        }
    }

    IReadOnlyList<IMarkdownBlock> IChildMarkdownBlockContainer.ChildBlocks => ChildBlocks;

    /// <summary>Adds a block to the cell, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public IMarkdownBlock AddChildBlock(IMarkdownBlock block, int? index = null) =>
        MarkdownObjectTreeBinder.AddChildBlock(this, ChildBlockList, block, index);

    /// <summary>Removes a block from the cell.</summary>
    /// <returns><c>true</c> when the block was part of the cell.</returns>
    public bool RemoveChildBlock(IMarkdownBlock block) =>
        MarkdownObjectTreeBinder.RemoveChildBlock(this, ChildBlockList, block);
    IReadOnlyList<MarkdownSyntaxNode>? ISyntaxChildrenMarkdownBlock.ProvidedSyntaxChildren => SyntaxChildren;

    IReadOnlyList<MarkdownSyntaxNode> IOwnedSyntaxChildrenMarkdownBlock.BuildOwnedSyntaxChildren() {
        return MarkdownBlockSyntaxBuilder.BuildCanonicalChildSyntaxNodes(SyntaxChildren, ChildBlocks);
    }

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (TableCell)captured;
        SyntaxChildren = map.Retarget(source.SyntaxChildren);
    }
}
