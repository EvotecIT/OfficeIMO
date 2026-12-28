namespace OfficeIMO.Markdown;


/// <summary>
/// Compatibility-first recursive rewriter for markdown block trees.
/// </summary>
public abstract class MarkdownRewriter {
    /// <summary>Rewrites the document in place and returns it.</summary>
    public virtual MarkdownDocument Rewrite(MarkdownDocument document) {
        ArgumentNullException.ThrowIfNull(document);

        var rewritten = RewriteBlocks(document.Blocks);
        document.ReplaceBlocks(rewritten);
        return document;
    }

    /// <summary>Rewrites a block sequence in order.</summary>
    protected virtual IReadOnlyList<IMarkdownBlock> RewriteBlocks(IEnumerable<IMarkdownBlock> blocks) {
        var rewritten = new List<IMarkdownBlock>();
        foreach (var block in blocks) {
            if (block == null) {
                continue;
            }

            rewritten.Add(RewriteBlock(block));
        }

        return rewritten;
    }

    /// <summary>Rewrites a single block after recursively rewriting its owned child blocks.</summary>
    protected virtual IMarkdownBlock RewriteBlock(IMarkdownBlock block) {
        IMarkdownBlock current = block ?? throw new ArgumentNullException(nameof(block));

        switch (current) {
            case QuoteBlock quote:
                RewriteMutableBlockList(quote.ChildBlockList);
                quote.ClearSyntaxCache();
                break;
            case DetailsBlock details:
                RewriteMutableBlockList(details.ChildBlockList);
                details.ClearSyntaxCache();
                break;
            case OrderedListBlock ordered:
                RewriteListItems(ordered.ItemList);
                break;
            case UnorderedListBlock unordered:
                RewriteListItems(unordered.ItemList);
                break;
            case DefinitionListBlock definitions:
                RewriteDefinitionList(definitions);
                break;
            case FootnoteDefinitionBlock footnote:
                current = RewriteFootnote(footnote);
                break;
            case TableBlock table:
                RewriteTable(table);
                break;
            case CalloutBlock callout:
                current = RewriteCallout(callout);
                break;
        }

        var rewritten = RewriteCurrentBlock(current) ?? current;
        return PreserveSourceSpan(current, rewritten);
    }

    /// <summary>Hook invoked after child blocks have already been rewritten.</summary>
    protected virtual IMarkdownBlock RewriteCurrentBlock(IMarkdownBlock block) => block;

    /// <summary>Rewrites each non-null entry of a mutable block list in place.</summary>
    protected void RewriteMutableBlockList(IList<IMarkdownBlock> blocks) {
        for (var i = 0; i < blocks.Count; i++) {
            var block = blocks[i];
            if (block == null) {
                continue;
            }

            blocks[i] = RewriteBlock(block);
        }
    }

    /// <summary>Rewrites the child blocks owned by each list item.</summary>
    protected virtual void RewriteListItems(IList<ListItem> items) {
        for (var i = 0; i < items.Count; i++) {
            var item = items[i];
            if (item == null) {
                continue;
            }

            item.ReplaceChildBlocks(RewriteBlocks(item.ChildBlocks));
        }
    }

    /// <summary>Rewrites every definition body and clears the list's cached syntax.</summary>
    protected virtual void RewriteDefinitionList(DefinitionListBlock block) {
        var groups = block.Groups;
        for (var groupIndex = 0; groupIndex < groups.Count; groupIndex++) {
            var group = groups[groupIndex];
            if (group == null) {
                continue;
            }

            for (var definitionIndex = 0; definitionIndex < group.Definitions.Count; definitionIndex++) {
                RewriteMutableBlockList(group.Definitions[definitionIndex].ChildBlockList);
            }
        }

        block.ClearSyntaxCache();
    }

    /// <summary>Rewrites blocks contained by the table's header and body cells.</summary>
    protected virtual void RewriteTable(TableBlock table) {
        table.KeepRowTexts();
        RewriteTableCells(table.StructuredHeaders);
        if (table.StructuredRows == null) {
            return;
        }

        for (var i = 0; i < table.StructuredRows.Count; i++) {
            RewriteTableCells(table.StructuredRows[i]);
        }
    }

    /// <summary>Rewrites child blocks in each supplied table cell, ignoring a null sequence.</summary>
    protected void RewriteTableCells(IEnumerable<TableCell>? cells) {
        if (cells == null) {
            return;
        }

        foreach (var cell in cells) {
            if (cell == null) {
                continue;
            }

            RewriteMutableBlockList(cell.ChildBlockList);
        }
    }

    /// <summary>Rebuilds a footnote definition from its rewritten child blocks.</summary>
    protected virtual FootnoteDefinitionBlock RewriteFootnote(FootnoteDefinitionBlock block) {
        if (block.ChildBlocks.Count == 0) {
            return block;
        }

        var rewrittenBlocks = RewriteBlocks(block.ChildBlocks);
        return new FootnoteDefinitionBlock(block.Label, block.Text, rewrittenBlocks, syntaxChildren: null);
    }

    /// <summary>Rebuilds a callout from its rewritten child blocks.</summary>
    protected virtual CalloutBlock RewriteCallout(CalloutBlock block) {
        if (block.ChildBlocks.Count == 0) {
            return block;
        }

        var rewrittenChildren = RewriteBlocks(block.ChildBlocks);
        return new CalloutBlock(block.Kind, block.TitleInlines, rewrittenChildren, syntaxChildren: null);
    }

    private static IMarkdownBlock PreserveSourceSpan(IMarkdownBlock original, IMarkdownBlock rewritten) {
        if (ReferenceEquals(original, rewritten)
            || original is not MarkdownObject originalObject
            || rewritten is not MarkdownObject rewrittenObject
            || rewrittenObject.SourceSpan.HasValue
            || !originalObject.SourceSpan.HasValue) {
            return rewritten;
        }

        rewrittenObject.SourceSpan = originalObject.SourceSpan;
        return rewritten;
    }
}
