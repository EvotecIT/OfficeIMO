namespace OfficeIMO.Markdown;

internal static class MarkdownObjectTreeBinder {
    internal static void BindDocument(MarkdownDocument document, MarkdownSyntaxNode? syntaxTree = null) =>
        BindDocument(document, syntaxTree, visited: null);

    /// <summary>
    /// Binds the document and, when <paramref name="visited"/> is supplied, records every bound object in
    /// binding order. Two documents with the same structure record corresponding objects at the same index.
    /// </summary>
    internal static void BindDocument(MarkdownDocument document, MarkdownSyntaxNode? syntaxTree, MarkdownObjectSequence? visited) {
        ArgumentNullException.ThrowIfNull(document);

        document.CompletePendingBinding();
        BindObject(document, parent: null, indexInParent: null, visited);

        if (syntaxTree != null) {
            MapSourceSpans(syntaxTree);
        }

        document.MarkObjectTreeBound();
    }

    internal static void BindSourceSpans(MarkdownSyntaxNode syntaxNode) {
        ArgumentNullException.ThrowIfNull(syntaxNode);

        MapSourceSpans(syntaxNode);
    }

    internal static IReadOnlyList<MarkdownObject> GetChildObjects(MarkdownObject parent) {
        if (parent == null || !CanContainChildObjects(parent)) {
            return Array.Empty<MarkdownObject>();
        }

        var children = new List<MarkdownObject>();
        foreach (var child in EnumerateChildObjects(parent)) {
            if (child != null) {
                children.Add(child);
            }
        }

        return children;
    }

    /// <summary>
    /// The object before (<paramref name="offset"/> -1) or after (1) <paramref name="node"/> in its parent,
    /// or null when there is none.
    /// </summary>
    internal static MarkdownObject? GetSibling(MarkdownObject node, int offset) {
        if (node.Parent is not { } parent || node.IndexInParent is not int index) {
            return null;
        }

        // The usual containers answer by index while the node is still where it was bound, and containers
        // that also hold items outside the object tree by the item positions found earlier. Otherwise (a
        // container changed since it was bound) the parent's current children are searched instead.
        int siblingIndex = index + offset;
        if (TryGetIndexedChild(parent, index, out MarkdownObject? current) && ReferenceEquals(current, node)) {
            if (siblingIndex < 0) return null;
            if (TryGetIndexedChild(parent, siblingIndex, out MarkdownObject? sibling)) return sibling;
        }

        if (TryGetSiblingAmongItems(parent, node, index, offset, out MarkdownObject? neighbour)) return neighbour;

        IReadOnlyList<MarkdownObject> children = GetChildObjects(parent);
        for (int i = 0; i < children.Count; i++) {
            if (ReferenceEquals(children[i], node)) {
                siblingIndex = i + offset;
                return siblingIndex >= 0 && siblingIndex < children.Count ? children[siblingIndex] : null;
            }
        }

        return null;
    }

    // Where the objects of a container sit among its items, kept only for containers that mix objects with
    // custom blocks or inlines outside the object tree. Every use is checked against the current items.
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<MarkdownObject, ItemPositions> s_itemPositions = new();

    private sealed class ItemPositions {
        internal int[] Values = Array.Empty<int>();
    }

    private static bool TryGetSiblingAmongItems(MarkdownObject parent, MarkdownObject node, int index, int offset, out MarkdownObject? sibling) {
        sibling = null;
        MarkdownObject? leading = parent switch {
            MarkdownDocument document => document.DocumentHeader,
            CalloutBlock callout => callout.TitleInlines,
            DetailsBlock details => details.Summary,
            _ => null
        };

        int position = -1;
        if (!ReferenceEquals(node, leading)) {
            int objectIndex = leading == null ? index : index - 1;
            if (objectIndex < 0) return false;
            position = objectIndex;
            if (!IsItemAt(parent, position, node)) {
                ItemPositions known = s_itemPositions.GetValue(parent, static _ => new ItemPositions());
                int[] positions = known.Values;
                if (objectIndex >= positions.Length || !IsItemAt(parent, positions[objectIndex], node)) {
                    known.Values = positions = FindObjectPositions(parent);
                    if (objectIndex >= positions.Length || !IsItemAt(parent, positions[objectIndex], node)) return false;
                }

                position = positions[objectIndex];
            }
        } else if (offset < 0) {
            return true;
        }

        for (int i = position + offset; i >= 0; i += offset) {
            if (!TryGetItem(parent, i, out object? item)) return false;
            if (item == null) return true;
            sibling = item as MarkdownObject;
            if (sibling != null) return true;
        }

        sibling = leading;
        return true;
    }

    private static int[] FindObjectPositions(MarkdownObject parent) {
        var positions = new List<int>();
        for (int i = 0; TryGetItem(parent, i, out object? item) && item != null; i++) {
            if (item is MarkdownObject) positions.Add(i);
        }

        return positions.ToArray();
    }

    private static bool IsItemAt(MarkdownObject parent, int position, MarkdownObject node) =>
        TryGetItem(parent, position, out object? item) && ReferenceEquals(item, node);

    /// <summary>Reads a container's block or inline, null past the end. False when the container has no such list.</summary>
    private static bool TryGetItem(MarkdownObject parent, int position, out object? item) {
        item = null;
        switch (parent) {
            case InlineSequence sequence:
                if (position < sequence.NodeCount) item = sequence.NodeAt(position);
                return true;
            case ListItem listItem:
                bool read = listItem.TryGetChildBlock(position, out IMarkdownBlock? itemBlock);
                item = itemBlock;
                return read;
            case MarkdownDocument document:
                if (position < document.Blocks.Count) item = document.Blocks[position];
                return true;
            // These place other children before or instead of their blocks.
            case IMarkdownListBlock or TableBlock or TableRow or DefinitionListBlock or DefinitionListGroup or DefinitionListEntry or
                IInlineSyntaxMarkdownBlock or IInlineContainerMarkdownInline:
                return false;
            case IChildMarkdownBlockContainer container:
                IReadOnlyList<IMarkdownBlock> blocks = container.ChildBlocks;
                if (position < blocks.Count) item = blocks[position];
                return true;
            default:
                return false;
        }
    }

    private static bool TryGetIndexedChild(MarkdownObject parent, int index, out MarkdownObject? child) {
        child = null;
        object? item;
        switch (parent) {
            case InlineSequence sequence:
                if (index >= sequence.NodeCount) return true;
                item = sequence.NodeAt(index);
                break;
            case MarkdownDocument document when document.DocumentHeader == null:
                if (index >= document.Blocks.Count) return true;
                item = document.Blocks[index];
                break;
            case IMarkdownListBlock list:
                if (index >= list.ListItems.Count) return true;
                item = list.ListItems[index];
                break;
            // ChildBlocks builds its list on every read.
            case ListItem listItem:
                if (!listItem.TryGetChildBlock(index, out IMarkdownBlock? itemBlock)) return false;
                if (itemBlock == null) return true;
                item = itemBlock;
                break;
            case TableBlock table:
                var header = table.HeaderRow;
                int rowIndex = header == null ? index : index - 1;
                if (rowIndex >= table.BodyRows.Count) return true;
                item = rowIndex < 0 ? header : table.BodyRows[rowIndex];
                break;
            case TableRow row:
                if (index >= row.Cells.Count) return true;
                item = row.Cells[index];
                break;
            case DefinitionListBlock definitionList:
                if (index >= definitionList.Groups.Count) return true;
                item = definitionList.Groups[index];
                break;
            case DefinitionListGroup group:
                int definitionIndex = index - group.TermItems.Count;
                if (definitionIndex >= group.Definitions.Count) return true;
                item = definitionIndex < 0 ? group.TermItems[index] : group.Definitions[definitionIndex];
                break;
            case DefinitionListDefinition definition:
                if (index >= definition.ChildBlocks.Count) return true;
                item = definition.ChildBlocks[index];
                break;
            default:
                // Containers of blocks, some of them after a title, summary or front matter.
                int blockIndex = index - (parent is CalloutBlock or MarkdownDocument or DetailsBlock { Summary: not null } ? 1 : 0);
                var blocks = parent is MarkdownDocument headed ? headed.Blocks : (parent as IChildMarkdownBlockContainer)?.ChildBlocks;
                if (blocks == null || blockIndex < 0 || blockIndex >= blocks.Count) return false;
                item = blocks[blockIndex];
                break;
        }

        child = item as MarkdownObject;
        return child != null && child.IsPlacedAt(parent, index);
    }

    private static bool CanContainChildObjects(MarkdownObject parent) =>
        parent is MarkdownDocument ||
        parent is HeadingBlock ||
        parent is CalloutBlock ||
        parent is DetailsBlock ||
        parent is IMarkdownListBlock ||
        parent is ListItem ||
        parent is TableBlock ||
        parent is TableRow ||
        parent is TableCell ||
        parent is DefinitionListBlock ||
        parent is DefinitionListGroup ||
        parent is DefinitionListTerm ||
        parent is DefinitionListEntry ||
        parent is DefinitionListDefinition ||
        parent is InlineSequence ||
        parent is IInlineSyntaxMarkdownBlock ||
        parent is IInlineContainerMarkdownInline ||
        parent is IChildMarkdownBlockContainer;

    internal static IEnumerable<MarkdownObject> EnumerateChildObjects(MarkdownObject parent) {
        switch (parent) {
            case MarkdownDocument document:
                if (document.DocumentHeader is MarkdownObject headerObject) {
                    yield return headerObject;
                }

                for (int i = 0; i < document.Blocks.Count; i++) {
                    if (document.Blocks[i] is MarkdownObject blockObject) {
                        yield return blockObject;
                    }
                }
                yield break;

            case HeadingBlock heading:
                yield return heading.Inlines;
                yield break;

            case CalloutBlock callout:
                yield return callout.TitleInlines;
                for (int i = 0; i < callout.ChildBlocks.Count; i++) {
                    if (callout.ChildBlocks[i] is MarkdownObject calloutChild) {
                        yield return calloutChild;
                    }
                }
                yield break;

            case DetailsBlock details:
                if (details.Summary is MarkdownObject summaryObject) {
                    yield return summaryObject;
                }

                for (int i = 0; i < details.ChildBlocks.Count; i++) {
                    if (details.ChildBlocks[i] is MarkdownObject detailsChild) {
                        yield return detailsChild;
                    }
                }
                yield break;

            case IMarkdownListBlock listBlock:
                for (int i = 0; i < listBlock.ListItems.Count; i++) {
                    yield return listBlock.ListItems[i];
                }
                yield break;

            case ListItem listItem:
                var listItemBlocks = listItem.ChildBlocks;
                for (int i = 0; i < listItemBlocks.Count; i++) {
                    if (listItemBlocks[i] is MarkdownObject listItemChild) {
                        yield return listItemChild;
                    }
                }
                yield break;

            case TableBlock table:
                var headerRow = table.HeaderRow;
                if (headerRow != null) {
                    yield return headerRow;
                }

                var rows = table.BodyRows;
                for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
                    yield return rows[rowIndex];
                }
                yield break;

            case TableRow row:
                for (int i = 0; i < row.Cells.Count; i++) {
                    yield return row.Cells[i];
                }
                yield break;

            case TableCell cell:
                for (int i = 0; i < cell.ChildBlocks.Count; i++) {
                    if (cell.ChildBlocks[i] is MarkdownObject cellBlock) {
                        yield return cellBlock;
                    }
                }
                yield break;

            case DefinitionListBlock definitionList:
                for (int i = 0; i < definitionList.Groups.Count; i++) {
                    yield return definitionList.Groups[i];
                }
                yield break;

            case DefinitionListGroup definitionGroup:
                for (int i = 0; i < definitionGroup.TermItems.Count; i++) {
                    yield return definitionGroup.TermItems[i];
                }

                for (int i = 0; i < definitionGroup.Definitions.Count; i++) {
                    yield return definitionGroup.Definitions[i];
                }
                yield break;

            case DefinitionListTerm term:
                yield return term.Inlines;
                yield break;

            case DefinitionListEntry definitionEntry:
                yield return definitionEntry.Term;
                yield return definitionEntry.Definition;
                yield break;

            case DefinitionListDefinition definition:
                for (int i = 0; i < definition.ChildBlocks.Count; i++) {
                    if (definition.ChildBlocks[i] is MarkdownObject definitionBlock) {
                        yield return definitionBlock;
                    }
                }
                yield break;

            case InlineSequence inlineSequence:
                for (int i = 0; i < inlineSequence.NodeCount; i++) {
                    if (inlineSequence.NodeAt(i) is MarkdownObject inlineNode) {
                        yield return inlineNode;
                    }
                }
                yield break;
        }

        if (parent is IInlineSyntaxMarkdownBlock inlineBlock && inlineBlock.SyntaxInlines is MarkdownObject inlineBlockObject) {
            yield return inlineBlockObject;
        }

        if (parent is IInlineContainerMarkdownInline inlineContainer && inlineContainer.NestedInlines is MarkdownObject nestedInlines) {
            yield return nestedInlines;
        }

        if (parent is IChildMarkdownBlockContainer container) {
            // Tables and definition lists build this list on every read.
            IReadOnlyList<IMarkdownBlock> children = container.ChildBlocks;
            for (int i = 0; i < children.Count; i++) {
                if (children[i] is MarkdownObject childBlock) {
                    yield return childBlock;
                }
            }
        }
    }

    // Parsed and hand-built trees can be deeper than the call stack allows, so binding walks the
    // tree with an explicit stack. A parent places its children when it is visited and children
    // are pushed in reverse, so containers are still visited in pre-order. Leaf text, code and
    // break nodes, most of a parsed tree, are placed without being visited.
    private static void BindObject(
        MarkdownObject node,
        MarkdownObject? parent,
        int? indexInParent,
        MarkdownObjectSequence? visited) {
        node.SetTreePosition(parent, indexInParent);
        visited?.Add(node);
        // The walk's scratch collections are kept for the next binding on this thread; a binding
        // that starts while one is running takes its own.
        var pending = t_pending ?? new ObjectBuffer();
        var children = t_children ?? new ObjectBuffer();
        t_pending = null;
        t_children = null;
        try {
            BindObjectTree(node, visited, pending, children);
        } finally {
            pending.Clear();
            children.Clear();
            if (children.Capacity <= MaxRetainedScratchCapacity && pending.Capacity <= MaxRetainedScratchCapacity) {
                t_children = children;
                t_pending = pending;
            }
        }
    }

    /// <summary>
    /// Places a block just appended to a bound document, so building a document block by block does not
    /// re-bind every earlier block. The block before it is bound again too, which picks up edits made to the
    /// most recently added block. Returns false when the document has to be bound in full instead.
    /// </summary>
    internal static bool TryBindAppendedBlock(MarkdownDocument document, IMarkdownBlock appended) {
        if (appended is not MarkdownObject block) {
            return true;
        }

        IReadOnlyList<IMarkdownBlock> blocks = document.Blocks;
        if (blocks.Count == 0 || !ReferenceEquals(blocks[blocks.Count - 1], appended)) {
            return false;
        }

        // The previous child is the nearest earlier block that is an object, or the front matter.
        MarkdownObject? previous = null;
        for (int i = blocks.Count - 2; i >= 0 && previous == null; i--) {
            previous = blocks[i] as MarkdownObject;
        }

        previous ??= document.DocumentHeader;
        int index = 0;
        if (previous != null) {
            if (!ReferenceEquals(previous.Parent, document) || previous.IndexInParent is not int previousIndex) {
                return false;
            }

            index = previousIndex + 1;
            // Builders often edit the block they just added (p.Inlines.Bold(...)) before adding the next
            // one, so the previous block's subtree is bound again rather than only relinked.
            BindObject(previous, document, previousIndex, visited: null);
        }

        BindObject(block, document, index, visited: null);
        return true;
    }

    /// <summary>Adds a block to a container's list and places it and the blocks after it in the object tree.</summary>
    internal static IMarkdownBlock AddChildBlock(MarkdownObject parent, List<IMarkdownBlock> blocks, IMarkdownBlock block, int? index) {
        blocks.AddChild(block, index, nameof(block));
        // A container added to itself keeps its place in the tree; conversions report the cycle.
        if (block is not MarkdownObject node || IsSelfOrAncestor(node, parent)) return block;

        // Appending leaves every earlier position as it was.
        if (blocks.Count > 1 && ReferenceEquals(blocks[blocks.Count - 1], block) &&
            blocks[blocks.Count - 2] is MarkdownObject previous && ReferenceEquals(previous.Parent, parent) &&
            previous.IndexInParent is int previousIndex) {
            node.SetTreePosition(parent, previousIndex + 1);
        } else {
            PlaceChildren(parent);
        }

        BindAddedSubtree(node, parent);
        return block;
    }

    // A container outside a document is bound when it joins one. The added blocks can hold each other in a
    // cycle, so every object is placed once.
    private static void BindAddedSubtree(MarkdownObject node, MarkdownObject parent) {
        if (IsLeafObject(node)) return;
        MarkdownObject root = parent;
        while (root.Parent is { } next) root = next;
        if (root is not MarkdownDocument) return;

        var placed = new HashSet<MarkdownObject>(node.AncestorsAndSelf(), OfficeIMO.Internal.OfficeReferenceEqualityComparer<MarkdownObject>.Instance);
        var pending = new Stack<MarkdownObject>();
        pending.Push(node);
        while (pending.Count > 0) {
            MarkdownObject current = pending.Pop();
            IReadOnlyList<MarkdownObject> children = GetChildObjects(current);
            for (int i = 0; i < children.Count; i++) {
                if (!placed.Add(children[i])) continue;
                children[i].SetTreePosition(current, i);
                pending.Push(children[i]);
            }
        }
    }

    private static bool IsSelfOrAncestor(MarkdownObject node, MarkdownObject of) {
        for (MarkdownObject? current = of; current != null; current = current.Parent) {
            if (ReferenceEquals(current, node)) return true;
        }

        return false;
    }

    /// <summary>Removes a block from a container's list and places the blocks after it again.</summary>
    internal static bool RemoveChildBlock(MarkdownObject parent, List<IMarkdownBlock> blocks, IMarkdownBlock block) {
        int position = blocks.FindIndex(candidate => ReferenceEquals(candidate, block));
        if (position < 0) return false;
        blocks.RemoveAt(position);
        if (block is MarkdownObject node && ReferenceEquals(node.Parent, parent)) node.SetTreePosition(null, null);
        PlaceChildren(parent);
        return true;
    }

    /// <summary>Places a details block's new summary and the blocks after it.</summary>
    internal static void ReplaceSummary(DetailsBlock details, SummaryBlock? previous) {
        if (previous != null && ReferenceEquals(previous.Parent, details)) previous.SetTreePosition(null, null);
        // A block still being built is placed when it gets children or joins a document.
        if (details.Parent == null && details.ChildBlocks.Count == 0) return;
        PlaceChildren(details);
        if (details.Summary is { } summary) BindAddedSubtree(summary, details);
    }

    internal static void PlaceChildren(MarkdownObject parent) {
        IReadOnlyList<MarkdownObject> children = GetChildObjects(parent);
        for (int i = 0; i < children.Count; i++) {
            if (ReferenceEquals(children[i].Parent, parent) || !IsSelfOrAncestor(children[i], parent)) children[i].SetTreePosition(parent, i);
        }
    }

    /// <summary>Places an inline just added to a sequence that is already part of a bound tree.</summary>
    internal static void BindAppendedInline(InlineSequence sequence, IMarkdownInline appended) {
        if (appended is not MarkdownObject node) {
            return;
        }

        MarkdownObject? previous = null;
        for (int i = sequence.NodeCount - 2; i >= 0 && previous == null; i--) {
            previous = sequence.NodeAt(i) as MarkdownObject;
        }

        int index = 0;
        if (previous != null) {
            if (!ReferenceEquals(previous.Parent, sequence) || previous.IndexInParent is not int previousIndex) {
                RebindSubtree(sequence);
                return;
            }

            index = previousIndex + 1;
        }

        BindObject(node, sequence, index, visited: null);
    }

    /// <summary>Binds a node's subtree again in place, keeping the node's own position.</summary>
    internal static void RebindSubtree(MarkdownObject node) =>
        BindObject(node, node.Parent, node.IndexInParent, visited: null);

    private const int MaxRetainedScratchCapacity = 16 * 1024;
    [ThreadStatic] private static ObjectBuffer? t_pending;
    [ThreadStatic] private static ObjectBuffer? t_children;

    // A growable list of objects used as the walk's stack and child list. Objects are kept in a
    // struct, so storing one needs no array type check (MarkdownObject is not sealed).
    private sealed class ObjectBuffer {
        private MarkdownObjectSequence.Slot[] _items = new MarkdownObjectSequence.Slot[16];

        internal int Count;

        internal int Capacity => _items.Length;

        internal MarkdownObjectSequence.Slot[] Items => _items;

        internal MarkdownObject this[int index] => _items[index].Value;

        internal void Add(MarkdownObject item) {
            if (Count == _items.Length) {
                Array.Resize(ref _items, _items.Length * 2);
            }

            _items[Count++].Value = item;
        }

        internal MarkdownObject Pop() {
            ref MarkdownObjectSequence.Slot slot = ref _items[--Count];
            MarkdownObject item = slot.Value;
            slot.Value = null!;
            return item;
        }

        internal void Clear() {
            Array.Clear(_items, 0, Count);
            Count = 0;
        }
    }

    private static void BindObjectTree(
        MarkdownObject node,
        MarkdownObjectSequence? visited,
        ObjectBuffer pending,
        ObjectBuffer children) {
        pending.Add(node);

        while (pending.Count > 0) {
            MarkdownObject current = pending.Pop();

            children.Clear();
            if (!TryCollectKnownChildren(current, children)) {
                var childObjects = GetChildObjects(current);
                for (int i = 0; i < childObjects.Count; i++) {
                    childObjects[i].SetTreePosition(current, i);
                    children.Add(childObjects[i]);
                }
            }

            visited?.AddRange(children.Items, children.Count);
            for (int i = children.Count - 1; i >= 0; i--) {
                MarkdownObject child = children[i];
                if (!IsLeafObject(child)) {
                    pending.Add(child);
                }
            }
        }
    }

    // Sealed types that never hold child objects. Text runs are the most common leaf, and sequences,
    // paragraphs and list items the most common containers, so those are answered first.
    private static bool IsLeafObject(MarkdownObject node) {
        if (node is MarkdownTextRun) {
            return true;
        }

        if (node is InlineSequence or ParagraphBlock or ListItem) {
            return false;
        }

        return node is CodeSpanInline or SoftBreakInline or HardBreakInline or CodeBlock
            or ImageInline or HtmlRawInline or HorizontalRuleBlock or HtmlRawBlock;
    }

    private static bool TryCollectKnownChildren(MarkdownObject parent, ObjectBuffer output) {
        switch (parent) {
            // The two most common containers come first; neither matches an earlier case below.
            case InlineSequence inlineSequence:
                CollectChildren(inlineSequence, output);
                return true;

            case ParagraphBlock paragraph:
                CollectOnlyChild(parent, ((IInlineSyntaxMarkdownBlock)paragraph).SyntaxInlines, output);
                return true;

            case MarkdownDocument document when document.DocumentHeader == null:
                CollectChildren(parent, leadingChild: null, document.Blocks, output);
                return true;

            case HeadingBlock heading:
                CollectOnlyChild(parent, heading.Inlines, output);
                return true;

            // Sealed list types are matched by class before the interface check.
            case UnorderedListBlock unorderedList:
                CollectChildren(parent, leadingChild: null, ((IMarkdownListBlock)unorderedList).ListItems, output);
                return true;

            case OrderedListBlock orderedList:
                CollectChildren(parent, leadingChild: null, ((IMarkdownListBlock)orderedList).ListItems, output);
                return true;

            case ListItem listItem when !listItem.HasAdditionalParagraphs:
                CollectChildren(
                    parent,
                    listItem.Content.NodeCount > 0 || listItem.NestedBlockCount == 0
                        ? listItem.LeadParagraphBlock
                        : null,
                    listItem.NestedBlocksOrEmpty,
                    output);
                return true;

            case ListItem listItem:
                CollectChildren(parent, leadingChild: null, listItem.ChildBlocks, output);
                return true;

            case IMarkdownListBlock listBlock:
                CollectChildren(parent, leadingChild: null, listBlock.ListItems, output);
                return true;

            case TableBlock table:
                var (tableHeader, tableBody) = table.GetHeaderAndBodyRows();
                CollectChildren(parent, tableHeader, tableBody, output);
                return true;

            case TableRow row:
                CollectChildren(parent, leadingChild: null, row.Cells, output);
                return true;

            case TableCell cell:
                CollectChildren(parent, leadingChild: null, cell.ChildBlocks, output);
                return true;

            // Implements only IChildMarkdownBlockContainer among the child-bearing interfaces.
            case QuoteBlock quote:
                CollectChildren(parent, leadingChild: null, ((IChildMarkdownBlockContainer)quote).ChildBlocks, output);
                return true;

            case IInlineSyntaxMarkdownBlock inlineBlock:
                CollectOnlyChild(parent, inlineBlock.SyntaxInlines, output);
                return true;

            case IInlineContainerMarkdownInline inlineContainer
                when inlineContainer is not IChildMarkdownBlockContainer
                && inlineContainer is not ISyntaxChildrenMarkdownBlock:
                if (inlineContainer.NestedInlines is MarkdownObject nestedInlines) {
                    CollectOnlyChild(parent, nestedInlines, output);
                }
                return true;

            default:
                return false;
        }
    }

    private static void CollectOnlyChild(MarkdownObject parent, MarkdownObject child, ObjectBuffer output) {
        child.SetTreePosition(parent, 0);
        output.Add(child);
    }

    private static void CollectChildren(InlineSequence parent, ObjectBuffer output) {
        int childIndex = 0;
        int count = parent.NodeCount;
        for (int i = 0; i < count; i++) {
            if (parent.NodeAt(i) is MarkdownObject child) {
                child.SetTreePosition(parent, childIndex++);
                output.Add(child);
            }
        }
    }

    // A non-generic copy per element type: shared generic code over reference types looks up its
    // type arguments at run time, which made this the binder's hottest path.
    private static void CollectChildren(MarkdownObject parent, MarkdownObject? leadingChild, IReadOnlyList<IMarkdownBlock> children, ObjectBuffer output) {
        int childIndex = 0;
        if (leadingChild != null) {
            leadingChild.SetTreePosition(parent, childIndex++);
            output.Add(leadingChild);
        }

        int count = children.Count;
        var list = children as List<IMarkdownBlock>;

        for (int i = 0; i < count; i++) {
            if ((list != null ? list[i] : children[i]) is not MarkdownObject child) {
                continue;
            }

            child.SetTreePosition(parent, childIndex++);
            output.Add(child);
        }
    }

    private static void CollectChildren(MarkdownObject parent, MarkdownObject? leadingChild, IReadOnlyList<ListItem> children, ObjectBuffer output) {
        int childIndex = 0;
        if (leadingChild != null) {
            leadingChild.SetTreePosition(parent, childIndex++);
            output.Add(leadingChild);
        }

        int count = children.Count;
        var list = children as List<ListItem>;

        for (int i = 0; i < count; i++) {
            if ((list != null ? list[i] : children[i]) is not MarkdownObject child) {
                continue;
            }

            child.SetTreePosition(parent, childIndex++);
            output.Add(child);
        }
    }
    private static void CollectChildren<T>(MarkdownObject parent, MarkdownObject? leadingChild, IReadOnlyList<T> children, ObjectBuffer output) {
        int childIndex = 0;
        if (leadingChild != null) {
            leadingChild.SetTreePosition(parent, childIndex++);
            output.Add(leadingChild);
        }


        for (int i = 0; i < children.Count; i++) {
            if (children[i] is not MarkdownObject child) {
                continue;
            }

            child.SetTreePosition(parent, childIndex++);
            output.Add(child);
        }
    }

    private static void MapSourceSpans(MarkdownSyntaxNode root) {
        var pending = new Stack<MarkdownSyntaxNode>();
        pending.Push(root);

        while (pending.Count > 0) {
            MarkdownSyntaxNode syntaxNode = pending.Pop();
            if (syntaxNode.AssociatedObject is MarkdownObject markdownObject) {
                markdownObject.BindSyntaxNode(syntaxNode);
                if (markdownObject is MarkdownInline inline) {
                    MarkdownInlineMetadataSourceSpans.ReleaseRedundantFormattingMetadata(inline);
                }
            }

            for (int i = syntaxNode.Children.Count - 1; i >= 0; i--) {
                pending.Push(syntaxNode.Children[i]);
            }
        }
    }
}
