namespace OfficeIMO.Markdown;

/// <summary>
/// List item content; supports plain and task (checklist) items.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class ListItem : MarkdownObject, IChildMarkdownBlockContainer, ISyntaxChildrenMarkdownBlock, IOwnedSyntaxChildrenMarkdownBlock {
    private readonly ParagraphBlock _leadParagraphBlock;
    // Additional paragraphs, the block views built for consumers, the task marker text and generic
    // attribute whitespace are rare, so they share one object created on first use.
    private ListItemRareState? _rare;
    private List<IMarkdownBlock>? _nestedBlocks;
    // Source spans and syntax children, set only by a parse that captures source information.
    private ListItemSourceState? _source;

    /// <summary>Inlines representing item content.</summary>
    public InlineSequence Content => _leadParagraphBlock.Inlines;
    /// <summary>Additional paragraphs inside the list item (multi-paragraph list items). Use <see cref="AddAdditionalParagraph"/> and <see cref="RemoveAdditionalParagraph"/> to change them.</summary>
    public IReadOnlyList<InlineSequence> AdditionalParagraphs => (IReadOnlyList<InlineSequence>?)_rare?.AdditionalParagraphs ?? Array.Empty<InlineSequence>();
    internal List<InlineSequence> AdditionalParagraphList => Rare.AdditionalParagraphs ??= new List<InlineSequence>();
    /// <summary>
    /// MarkdownParagraph blocks owned by this list item.
    /// This exposes list-item paragraph content as blocks for AST-style consumers.
    /// </summary>
    public IReadOnlyList<ParagraphBlock> ParagraphBlocks => ReadParagraphBlocks();
    /// <summary>Nested block content inside the list item (e.g., nested ordered/unordered lists, code blocks). Use <see cref="AddNestedBlock"/> and <see cref="RemoveNestedBlock"/> to change them.</summary>
    public IReadOnlyList<IMarkdownBlock> NestedBlocks => NestedBlocksOrEmpty;
    internal List<IMarkdownBlock> NestedBlockList => _nestedBlocks ??= new List<IMarkdownBlock>();

    /// <summary>Adds a paragraph after the item's content, or inserts it at <paramref name="index"/> among the additional paragraphs.</summary>
    /// <returns>The added paragraph.</returns>
    public InlineSequence AddAdditionalParagraph(InlineSequence paragraph, int? index = null) =>
        AdditionalParagraphList.AddChild(paragraph, index, nameof(paragraph));

    /// <summary>Removes an additional paragraph.</summary>
    /// <returns><c>true</c> when the paragraph was part of the item.</returns>
    public bool RemoveAdditionalParagraph(InlineSequence paragraph) =>
        _rare?.AdditionalParagraphs?.Remove(paragraph) == true;

    /// <summary>Adds a nested block (a nested list, code block, quote...) to the item, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public IMarkdownBlock AddNestedBlock(IMarkdownBlock block, int? index = null) =>
        NestedBlockList.AddChild(block, index, nameof(block));

    /// <summary>Removes a nested block.</summary>
    /// <returns><c>true</c> when the block was part of the item.</returns>
    public bool RemoveNestedBlock(IMarkdownBlock block) {
        int position = _nestedBlocks?.FindIndex(candidate => ReferenceEquals(candidate, block)) ?? -1;
        if (position < 0) return false;
        _nestedBlocks!.RemoveAt(position);
        return true;
    }

    /// <summary>Ordered AST-style view of all list-item child blocks, including lead paragraphs.</summary>
    public IReadOnlyList<IMarkdownBlock> ChildBlocks => ReadChildBlocks();
    IReadOnlyList<IMarkdownBlock> IChildMarkdownBlockContainer.ChildBlocks => ChildBlocks;
    /// <summary>True when rendered as a task item (<c>- [ ]</c> or <c>- [x]</c>).</summary>
    public bool IsTask { get; }
    /// <summary>Whether the task is checked.</summary>
    public bool Checked { get; }
    /// <summary>Source span of the list marker token (<c>-</c>, <c>*</c>, <c>+</c>, <c>1.</c>, or <c>1)</c>) when parsed from markdown.</summary>
    public MarkdownSourceSpan? MarkerSourceSpan { get => ReadSourceInformation(ref _source)?.MarkerSourceSpan; internal set { if (value.HasValue || ReadSourceInformation(ref _source) != null) Source.MarkerSourceSpan = value; } }
    /// <summary>Exact list marker token (<c>-</c>, <c>*</c>, <c>+</c>, <c>1.</c>, or <c>1)</c>) when parsed from markdown.</summary>
    public string? MarkerText { get; internal set; }
    /// <summary>Source span of the task marker token (<c>[ ]</c>, <c>[x]</c>, or <c>[X]</c>) when parsed from markdown.</summary>
    public MarkdownSourceSpan? TaskMarkerSourceSpan { get => ReadSourceInformation(ref _source)?.TaskMarkerSourceSpan; internal set { if (value.HasValue || ReadSourceInformation(ref _source) != null) Source.TaskMarkerSourceSpan = value; } }
    /// <summary>Exact task marker token (<c>[ ]</c>, <c>[x]</c>, or <c>[X]</c>) when parsed from markdown.</summary>
    public string? TaskMarkerText {
        get => _rare?.TaskMarkerText;
        internal set {
            if (value != null || _rare != null) {
                Rare.TaskMarkerText = value;
            }
        }
    }
    internal string GenericAttributeConsumedWhitespace {
        get => _rare?.GenericAttributeConsumedWhitespace ?? string.Empty;
        set {
            if (!string.IsNullOrEmpty(value) || _rare != null) {
                Rare.GenericAttributeConsumedWhitespace = value ?? string.Empty;
            }
        }
    }
    internal bool DefinitionLazyParagraphTailContinuation { get; set; }
    /// <summary>Indentation level (0 = top-level). Used for nested lists.</summary>
    public int Level { get; set; }
    /// <summary>Forces paragraph-wrapped loose rendering even when only the first paragraph and child blocks exist.</summary>
    public bool ForceLoose { get; set; }
    internal List<MarkdownSyntaxNode> SyntaxChildren => Source.SyntaxChildren ??= new List<MarkdownSyntaxNode>(4);
    private ListItemSourceState Source => ReadSourceInformation(ref _source) ?? (_source = new ListItemSourceState());
    IReadOnlyList<MarkdownSyntaxNode>? ISyntaxChildrenMarkdownBlock.ProvidedSyntaxChildren => ReadSourceInformation(ref _source)?.SyntaxChildren;
    // Markdown writing keeps abbreviation definitions found in the item's syntax children. A document
    // with abbreviation definitions captures source information while parsing, so an item whose
    // capture is deferred has none, and writing does not capture it.
    internal IReadOnlyList<MarkdownSyntaxNode>? SyntaxChildrenForWriting => _source?.SyntaxChildren;

    /// <summary>Creates a plain list item.</summary>
    public ListItem(InlineSequence content) {
        _leadParagraphBlock = new ParagraphBlock(content ?? new InlineSequence());
    }

    internal ParagraphBlock LeadParagraphBlock => _leadParagraphBlock;
    internal bool HasAdditionalParagraphs => _rare?.AdditionalParagraphs?.Count > 0;
    internal int NestedBlockCount => _nestedBlocks?.Count ?? 0;
    internal int AdditionalParagraphCount => _rare?.AdditionalParagraphs?.Count ?? 0;
    internal IReadOnlyList<IMarkdownBlock> NestedBlocksOrEmpty => _nestedBlocks ?? (IReadOnlyList<IMarkdownBlock>)Array.Empty<IMarkdownBlock>();
    internal int SyntaxBlockChildCount =>
        (IncludesLeadParagraphBlock ? 1 : 0)
        + (_rare?.AdditionalParagraphs?.Count ?? 0)
        + (_nestedBlocks?.Count ?? 0);

    internal IMarkdownBlock GetSyntaxBlockChild(int index) {
        if ((uint)index >= (uint)SyntaxBlockChildCount) {
            throw new ArgumentOutOfRangeException(nameof(index));
        }

        if (IncludesLeadParagraphBlock) {
            if (index == 0) {
                return _leadParagraphBlock;
            }
            index--;
        }

        int additionalParagraphCount = _rare?.AdditionalParagraphs?.Count ?? 0;
        if (index < additionalParagraphCount) {
            // Matching every paragraph again for each child would take quadratic time for a long item.
            ListItemRareState rare = _rare!;
            List<ParagraphBlock>? blocks = rare.AdditionalParagraphBlocks;
            if (blocks == null || blocks.Count != additionalParagraphCount || !ReferenceEquals(blocks[index].Inlines, rare.AdditionalParagraphs![index])) {
                blocks = SyncAdditionalParagraphBlocks();
            }

            return blocks[index];
        }

        return _nestedBlocks![index - additionalParagraphCount];
    }

    /// <summary>
    /// Reads one of <see cref="ChildBlocks"/> without building the list; <paramref name="block"/> is null past the end.
    /// Returns false when the paragraphs changed since their blocks were made.
    /// </summary>
    internal bool TryGetChildBlock(int index, out IMarkdownBlock? block) {
        block = null;
        if (IncludesLeadParagraphBlock && index-- == 0) {
            block = _leadParagraphBlock;
            return true;
        }

        int additional = AdditionalParagraphCount;
        if (index < additional) {
            List<ParagraphBlock>? made = _rare!.AdditionalParagraphBlocks;
            if (made == null || made.Count != additional || !ReferenceEquals(made[index].Inlines, _rare.AdditionalParagraphs![index])) return false;
            block = made[index];
            return true;
        }

        if (index - additional < NestedBlockCount) block = _nestedBlocks![index - additional];
        return true;
    }

    private bool IncludesLeadParagraphBlock =>
        Content.NodeCount > 0 || (!HasAdditionalParagraphs && NestedBlockCount == 0);

    private ListItem(InlineSequence content, bool isTask, bool isChecked) {
        _leadParagraphBlock = new ParagraphBlock(content ?? new InlineSequence());
        IsTask = isTask;
        Checked = isChecked;
    }

    /// <summary>Creates a plain text item.</summary>
    public static ListItem Text(string text) => new ListItem(new InlineSequence().Text(text));
    /// <summary>Creates a link item.</summary>
    public static ListItem Link(string text, string url, string? title = null) => new ListItem(new InlineSequence().Link(text, url, title));
    /// <summary>Creates a task (checklist) item.</summary>
    public static ListItem Task(string text, bool done = false) => new ListItem(new InlineSequence().Text(text), true, done);
    /// <summary>
    /// Creates a task (checklist) item using inline content.
    /// </summary>
    /// <param name="content">Inline content for the list item. When <c>null</c>, an empty sequence is used.</param>
    /// <param name="done">Whether the task should be marked as completed.</param>
    public static ListItem TaskInlines(InlineSequence content, bool done = false) => new ListItem(content ?? new InlineSequence(), true, done);

    internal IEnumerable<InlineSequence> Paragraphs() {
        if (Content.NodeCount > 0 || (AdditionalParagraphCount == 0 && NestedBlockCount == 0)) {
            yield return Content;
        }
        for (int i = 0; i < AdditionalParagraphCount; i++) yield return AdditionalParagraphs[i];
    }

    internal string RenderMarkdown() {
        if (AdditionalParagraphCount == 0 && Attributes.IsEmpty) {
            return Content.RenderMarkdown();
        }

        var parts = Paragraphs().Select(p => p.RenderMarkdown()).ToList();
        if (!Attributes.IsEmpty && parts.Count > 0) {
            var separator = string.IsNullOrEmpty(GenericAttributeConsumedWhitespace)
                ? " "
                : GenericAttributeConsumedWhitespace;
            parts[0] = parts[0].TrimEnd() + separator + MarkdownAttributeBlockRenderer.RenderInlineTrailing(Attributes);
        }

        return string.Join("\n\n", parts);
    }

    internal string RenderHtml() => RenderHtml(forceLoose: false);

    internal string RenderHtml(bool forceLoose, bool renderGenericAttributeConsumedWhitespace = true) {
        var sb = new StringBuilder();
        AppendHtml(sb, forceLoose, renderGenericAttributeConsumedWhitespace);
        return sb.ToString();
    }

    internal void AppendHtml(StringBuilder sb, bool forceLoose, bool renderGenericAttributeConsumedWhitespace = true) {
        bool renderLoose = forceLoose || ForceLoose;
        string checkbox = BuildCheckboxHtml();
        string attributeWhitespace = renderGenericAttributeConsumedWhitespace
            ? RenderGenericAttributeConsumedWhitespace()
            : string.Empty;
        if (!renderLoose && AdditionalParagraphCount == 0 && NestedBlockCount == 0) {
            sb.Append(checkbox);
            Content.AppendHtml(sb);
            sb.Append(attributeWhitespace);
            return;
        }

        if (renderLoose
            && Content.NodeCount == 0
            && AdditionalParagraphCount == 0
            && NestedBlockCount == 0) {
            sb.Append(checkbox);
            return;
        }

        // Tight list behavior: when there is exactly one paragraph, keep it inline even if child blocks exist.
        if (!renderLoose && AdditionalParagraphCount == 0) {
            int itemStart = sb.Length;
            sb.Append(checkbox);
            Content.AppendHtml(sb);
            sb.Append(attributeWhitespace);
            for (int i = 0; i < NestedBlockCount; i++) {
                AppendTightListItemChildSeparator(sb, itemStart, NestedBlocks[i]);
                MarkdownBlockRenderDispatcher.AppendTightListItemHtml(sb, NestedBlocks[i]);
            }
            return;
        }

        // When multiple paragraphs exist, wrap paragraph content in <p> tags.
        bool first = true;
        foreach (var p in Paragraphs()) {
            sb.Append("<p>");
            if (first && IsTask) sb.Append(checkbox);
            p.AppendHtml(sb);
            if (first) {
                sb.Append(attributeWhitespace);
            }
            sb.Append("</p>");
            first = false;
        }

        if (first) sb.Append(checkbox);
        for (int i = 0; i < NestedBlockCount; i++) {
            MarkdownBlockRenderDispatcher.AppendHtml(sb, NestedBlocks[i]);
        }
    }

    private static void AppendTightListItemChildSeparator(StringBuilder builder, int itemStart, IMarkdownBlock child) {
        // The item writes into its list's builder, so only its own output counts as preceding text.
        if (child is not TableBlock && child is not CustomContainerBlock ||
            builder.Length == itemStart ||
            char.IsWhiteSpace(builder[builder.Length - 1])) {
            return;
        }

        builder.Append(' ');
    }

    private string RenderGenericAttributeConsumedWhitespace() {
        if (Attributes.IsEmpty || string.IsNullOrEmpty(GenericAttributeConsumedWhitespace)) {
            return string.Empty;
        }

        return HtmlTextEncoder.Encode(GenericAttributeConsumedWhitespace, HtmlRenderContext.Options);
    }

    private string BuildCheckboxHtml() {
        if (!IsTask) {
            return string.Empty;
        }

        if (HtmlRenderContext.Options?.GitHubTaskListHtml == true) {
            return Checked
                ? "<input type=\"checkbox\" checked=\"\" disabled=\"\" /> "
                : "<input type=\"checkbox\" disabled=\"\" /> ";
        }

        return Checked
            ? "<input class=\"task-list-item-checkbox\" type=\"checkbox\" disabled checked> "
            : "<input class=\"task-list-item-checkbox\" type=\"checkbox\" disabled> ";
    }

    internal bool TryAbsorbTrailingParagraphBlocks(IReadOnlyList<IMarkdownBlock> trailingBlocks) {
        if (trailingBlocks == null || trailingBlocks.Count == 0) {
            return true;
        }

        for (int i = 0; i < trailingBlocks.Count; i++) {
            if (trailingBlocks[i] is not IParagraphMarkdownBlock paragraph) {
                AdditionalParagraphList.Clear();
                return false;
            }

            AdditionalParagraphList.Add(paragraph.ParagraphInlines);
        }

        return true;
    }

    internal void ReplaceChildBlocks(IReadOnlyList<IMarkdownBlock>? blocks) {
        var incoming = blocks?
            .Where(block => block != null)
            .ToList();
        var preserveSyntaxChildren = HasSameChildBlocks(incoming);
        IMarkdownInline[]? leadInlines = null;
        var additionalParagraphs = new List<InlineSequence>();
        var childBlocks = new List<IMarkdownBlock>();

        if (incoming != null && incoming.Count > 0) {
            var blockIndex = 0;
            if (incoming[0] is ParagraphBlock leadParagraph) {
                leadInlines = leadParagraph.Inlines.Nodes.Where(node => node != null).ToArray();
                blockIndex = 1;
            }

            while (blockIndex < incoming.Count && incoming[blockIndex] is ParagraphBlock additionalParagraph) {
                additionalParagraphs.Add(additionalParagraph.Inlines);
                blockIndex++;
            }

            for (; blockIndex < incoming.Count; blockIndex++) {
                childBlocks.Add(incoming[blockIndex]);
            }
        }

        if (!preserveSyntaxChildren) {
            SyntaxChildren.Clear();
        }

        Content.ReplaceItems(Array.Empty<IMarkdownInline>());
        AdditionalParagraphList.Clear();
        NestedBlockList.Clear();

        if (incoming == null || incoming.Count == 0) {
            return;
        }

        if (leadInlines != null) {
            Content.ReplaceItems(leadInlines);
        }

        for (int i = 0; i < additionalParagraphs.Count; i++) {
            AdditionalParagraphList.Add(additionalParagraphs[i]);
        }

        for (int i = 0; i < childBlocks.Count; i++) {
            NestedBlockList.Add(childBlocks[i]);
        }
    }

    private bool HasSameChildBlocks(IReadOnlyList<IMarkdownBlock>? blocks) {
        if (blocks == null) {
            return ChildBlocks.Count == 0;
        }

        var current = ChildBlocks;
        if (current.Count != blocks.Count) {
            return false;
        }

        for (int i = 0; i < current.Count; i++) {
            if (!ReferenceEquals(current[i], blocks[i])) {
                return false;
            }
        }

        return true;
    }

    internal bool RequiresLooseListRendering() => ForceLoose || AdditionalParagraphCount > 0;

    internal MarkdownSyntaxNode BuildSyntaxNode(MarkdownSyntaxNode? nestedList) {
        var markerChildren = BuildListMarkerSyntaxNodes();
        var contentChildren = MarkdownBlockSyntaxBuilder.GetOwnedSyntaxChildrenOrBuild(this);
        var attributeNode = MarkdownGenericAttributeSyntaxNodes.Create(this);
        int childCount = markerChildren.Count
            + contentChildren.Count
            + (attributeNode == null ? 0 : 1)
            + (nestedList == null ? 0 : 1);
        var children = new MarkdownSyntaxNode[childCount];
        int childIndex = 0;
        for (int i = 0; i < markerChildren.Count; i++) {
            children[childIndex++] = markerChildren[i];
        }
        for (int i = 0; i < contentChildren.Count; i++) {
            children[childIndex++] = contentChildren[i];
        }
        if (attributeNode != null) {
            children[childIndex++] = attributeNode;
        }
        if (nestedList != null) {
            children[childIndex] = nestedList;
        }

        string? literal = IsTask
            ? (Checked ? "[x]" : "[ ]")
            : null;

        return new MarkdownSyntaxNode(
            MarkdownSyntaxKind.ListItem,
            MarkdownBlockSyntaxBuilder.GetAggregateSpan(children),
            literal,
            children,
            this,
            attributes: Attributes);
    }

    private IReadOnlyList<MarkdownSyntaxNode> BuildListMarkerSyntaxNodes() {
        int markerCount = (MarkerSourceSpan.HasValue ? 1 : 0)
            + (TaskMarkerSourceSpan.HasValue ? 1 : 0);
        if (markerCount == 0) {
            return Array.Empty<MarkdownSyntaxNode>();
        }

        var children = new MarkdownSyntaxNode[markerCount];
        int markerIndex = 0;
        if (MarkerSourceSpan.HasValue) {
            children[markerIndex++] = new MarkdownSyntaxNode(MarkdownSyntaxKind.ListMarker, MarkerSourceSpan.Value, MarkerText);
        }

        if (TaskMarkerSourceSpan.HasValue) {
            children[markerIndex] = new MarkdownSyntaxNode(MarkdownSyntaxKind.TaskListMarker, TaskMarkerSourceSpan.Value, TaskMarkerText);
        }

        return children;
    }

    IReadOnlyList<MarkdownSyntaxNode> IOwnedSyntaxChildrenMarkdownBlock.BuildOwnedSyntaxChildren() => BuildOwnedSyntaxChildren();

    private IReadOnlyList<MarkdownSyntaxNode> BuildOwnedSyntaxChildren() {
        if (_source?.SyntaxChildren?.Count > 0) {
            return BuildCanonicalSyntaxChildrenPreservingSyntaxOnlyNodes();
        }

        return MarkdownBlockSyntaxBuilder.BuildChildSyntaxNodes(this);
    }

    private IReadOnlyList<MarkdownSyntaxNode> BuildCanonicalSyntaxChildrenPreservingSyntaxOnlyNodes() {
        var canonical = MarkdownBlockSyntaxBuilder.BuildCanonicalChildSyntaxNodes(_source?.SyntaxChildren, this);
        if (!HasSyntaxOnlyDefinitionChildren()) {
            return canonical;
        }

        var usedCanonicalChildren = new bool[canonical.Count];
        var children = new List<MarkdownSyntaxNode>(canonical.Count + SyntaxChildren.Count);
        for (int i = 0; i < SyntaxChildren.Count; i++) {
            var syntaxChild = SyntaxChildren[i];
            if (IsSyntaxOnlyDefinitionChild(syntaxChild)) {
                children.Add(MarkdownBlockSyntaxBuilder.CloneSyntaxNode(syntaxChild));
                continue;
            }

            var canonicalIndex = FindCanonicalChildForCachedSyntax(canonical, usedCanonicalChildren, syntaxChild);
            if (canonicalIndex >= 0) {
                children.Add(canonical[canonicalIndex]);
                usedCanonicalChildren[canonicalIndex] = true;
            }
        }

        for (int i = 0; i < canonical.Count; i++) {
            if (!usedCanonicalChildren[i]) {
                children.Add(canonical[i]);
            }
        }

        return children;
    }

    private bool HasSyntaxOnlyDefinitionChildren() {
        for (int i = 0; i < SyntaxChildren.Count; i++) {
            if (IsSyntaxOnlyDefinitionChild(SyntaxChildren[i])) {
                return true;
            }
        }

        return false;
    }

    private static bool IsSyntaxOnlyDefinitionChild(MarkdownSyntaxNode node) =>
        node != null
        && (node.Kind == MarkdownSyntaxKind.ReferenceLinkDefinition
            || node.Kind == MarkdownSyntaxKind.AbbreviationDefinition);

    private static int FindCanonicalChildForCachedSyntax(
        IReadOnlyList<MarkdownSyntaxNode> canonicalChildren,
        bool[] usedCanonicalChildren,
        MarkdownSyntaxNode syntaxChild) {
        for (int i = 0; i < canonicalChildren.Count; i++) {
            if (usedCanonicalChildren[i]) {
                continue;
            }

            if (ReferenceEquals(canonicalChildren[i].AssociatedObject, syntaxChild.AssociatedObject)) {
                return i;
            }
        }

        return -1;
    }

    // Several threads may read one document, so a list that callers can hold is never refilled: it is
    // returned while it still matches the item, and otherwise a finished one takes its place.
    private List<ParagraphBlock> ReadParagraphBlocks() {
        ListItemRareState rare = Rare;
        List<ParagraphBlock> additional = SyncAdditionalParagraphBlocks();
        int lead = IncludesLeadParagraphBlock ? 1 : 0;
        List<ParagraphBlock>? current = rare.ParagraphBlocks;
        if (current != null && current.Count == lead + additional.Count && (lead == 0 || ReferenceEquals(current[0], _leadParagraphBlock))) {
            int same = 0;
            while (same < additional.Count && ReferenceEquals(current[lead + same], additional[same])) same++;
            if (same == additional.Count) return current;
        }

        var blocks = new List<ParagraphBlock>(lead + additional.Count);
        if (lead != 0) blocks.Add(_leadParagraphBlock);
        blocks.AddRange(additional);
        rare.ParagraphBlocks = blocks;
        return blocks;
    }

    private List<IMarkdownBlock> ReadChildBlocks() {
        ListItemRareState rare = Rare;
        int count = SyntaxBlockChildCount;
        List<IMarkdownBlock>? current = rare.BlockChildren;
        if (current != null && current.Count == count) {
            int same = 0;
            while (same < count && ReferenceEquals(current[same], GetSyntaxBlockChild(same))) same++;
            if (same == count) return current;
        }

        var blocks = new List<IMarkdownBlock>(count);
        for (int i = 0; i < count; i++) blocks.Add(GetSyntaxBlockChild(i));
        rare.BlockChildren = blocks;
        return blocks;
    }

    // The lock gives readers on several threads the same block for a paragraph. A list in use is replaced, not changed.
    private List<ParagraphBlock> SyncAdditionalParagraphBlocks() {
        ListItemRareState rare = Rare;
        lock (rare) {
            int count = rare.AdditionalParagraphs?.Count ?? 0;
            List<ParagraphBlock>? current = rare.AdditionalParagraphBlocks;
            int same = 0;
            while (current != null && same < count && same < current.Count && ReferenceEquals(current[same].Inlines, rare.AdditionalParagraphs![same])) same++;
            if (current != null && same == count && current.Count == count) return current;

            var blocks = new List<ParagraphBlock>(count);
            for (int i = 0; i < count; i++) {
                InlineSequence paragraph = rare.AdditionalParagraphs![i] ?? new InlineSequence();
                blocks.Add(current != null && i < current.Count && ReferenceEquals(current[i].Inlines, paragraph) ? current[i] : new ParagraphBlock(paragraph));
            }

            rare.AdditionalParagraphBlocks = blocks;
            return blocks;
        }
    }

    private ListItemRareState Rare =>
        _rare ?? System.Threading.Interlocked.CompareExchange(ref _rare, new ListItemRareState(), null) ?? _rare!;

    internal override void AdoptCapturedSourceInformation(MarkdownObject captured, MarkdownCapturedObjectMap map) {
        var source = (ListItem)captured;
        _source = source._source;
        map.Retarget(_source?.SyntaxChildren);
    }
}

internal sealed class ListItemSourceState {
    internal List<MarkdownSyntaxNode>? SyntaxChildren;
    internal MarkdownSourceSpan? MarkerSourceSpan;
    internal MarkdownSourceSpan? TaskMarkerSourceSpan;
}

internal sealed class ListItemRareState {
    internal List<ParagraphBlock>? AdditionalParagraphBlocks;
    internal List<ParagraphBlock>? ParagraphBlocks;
    internal List<IMarkdownBlock>? BlockChildren;
    internal List<InlineSequence>? AdditionalParagraphs;
    internal string? TaskMarkerText;
    internal string GenericAttributeConsumedWhitespace = string.Empty;
}
