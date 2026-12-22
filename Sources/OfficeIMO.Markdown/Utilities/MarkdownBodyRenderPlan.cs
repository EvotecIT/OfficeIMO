namespace OfficeIMO.Markdown;

internal sealed class MarkdownBodyRenderPlan {
    private MarkdownBodyRenderPlan(
        IReadOnlyList<IMarkdownBlock> renderBlocks,
        IBodySidebarMarkdownBlock? sidebar,
        IReadOnlyList<IFootnoteSectionMarkdownBlock> footnotes,
        bool hasArrangedBlocks) {
        HasArrangedBlocks = hasArrangedBlocks;
        RenderBlocks = renderBlocks;
        Sidebar = sidebar;
        Footnotes = footnotes;
    }

    /// <summary>Whether the blocks include tables of contents or footnotes, which render outside the block order.</summary>
    internal bool HasArrangedBlocks { get; }
    internal IReadOnlyList<IMarkdownBlock> RenderBlocks { get; }
    internal IBodySidebarMarkdownBlock? Sidebar { get; }
    internal IReadOnlyList<IFootnoteSectionMarkdownBlock> Footnotes { get; }

    /// <summary>Plans the render of <paramref name="blocks"/>; <paramref name="realizedBlocks"/> is the render's own list with tables of contents resolved.</summary>
    internal static MarkdownBodyRenderPlan Create(IReadOnlyList<IMarkdownBlock> blocks, IReadOnlyList<IMarkdownBlock> realizedBlocks) {
        // Without a table of contents or a footnote every block renders in place, from the list the render already has.
        if (!NeedsArrangement(blocks)) {
            return new MarkdownBodyRenderPlan(realizedBlocks, sidebar: null, Array.Empty<IFootnoteSectionMarkdownBlock>(), hasArrangedBlocks: false);
        }

        // The plan keeps its own list, so block render extensions that change the document do not change
        // the blocks this render visits. The footnote list is created by the first footnote.
        var renderBlocks = new List<IMarkdownBlock>(blocks.Count);
        List<IFootnoteSectionMarkdownBlock>? footnotes = null;
        IBodySidebarMarkdownBlock? sidebar = null;

        for (int i = 0; i < blocks.Count; i++) {
            var block = blocks[i];

            if (block is IFootnoteSectionMarkdownBlock footnote) {
                (footnotes ??= new List<IFootnoteSectionMarkdownBlock>()).Add(footnote);
                continue;
            }

            if (ShouldSkipTocTitleHeading(blocks, i, block)) {
                continue;
            }

            if (block is IBodySidebarMarkdownBlock toc &&
                sidebar == null &&
                toc.UsesSidebarLayout()) {
                sidebar = toc;
                continue;
            }

            renderBlocks.Add(block);
        }

        return new MarkdownBodyRenderPlan(
            renderBlocks,
            sidebar,
            (IReadOnlyList<IFootnoteSectionMarkdownBlock>?)footnotes ?? Array.Empty<IFootnoteSectionMarkdownBlock>(),
            hasArrangedBlocks: true);
    }

    private static bool NeedsArrangement(IReadOnlyList<IMarkdownBlock> blocks) {
        for (int i = 0; i < blocks.Count; i++) {
            if (blocks[i] is IBodySidebarMarkdownBlock or IFootnoteSectionMarkdownBlock) {
                return true;
            }
        }

        return false;
    }

    private static bool ShouldSkipTocTitleHeading(IReadOnlyList<IMarkdownBlock> blocks, int index, IMarkdownBlock block) {
        if (block is not IHeadingMarkdownBlock) {
            return false;
        }

        if (index + 1 >= blocks.Count || blocks[index + 1] is not IBodySidebarMarkdownBlock toc) {
            return false;
        }

        return toc.SuppressesPrecedingHeadingTitle();
    }
}
