namespace OfficeIMO.Markdown;

public partial class MarkdownDocument {
    /// <summary>All blocks added to the document (excluding front matter).</summary>
    public IReadOnlyList<IMarkdownBlock> Blocks => BoundBlocks;
    /// <summary>Document-level front matter/header block when present.</summary>
    public FrontMatterBlock? DocumentHeader => _frontMatter as FrontMatterBlock;
    /// <summary>Structured document front matter entries when present.</summary>
    public IReadOnlyList<FrontMatterBlock.Entry> FrontMatterEntries => DocumentHeader?.Entries ?? Array.Empty<FrontMatterBlock.Entry>();
    /// <summary>All top-level document blocks in order, including front matter when present.</summary>
    public IReadOnlyList<IMarkdownBlock> TopLevelBlocks => BuildTopLevelBlocks();
    /// <summary>Whether the document has front matter.</summary>
    public bool HasDocumentHeader => DocumentHeader != null;

    internal MarkdownParseInfo? AttachedParseResult {
        get {
            EnsureSourceInformation();
            return _parseResult;
        }
    }

    /// <summary>Adds a block instance and returns that same typed block.</summary>
    /// <typeparam name="T">The block type.</typeparam>
    /// <param name="block">Block to append to the document.</param>
    /// <returns>The attached block.</returns>
    public T Add<T>(T block) where T : IMarkdownBlock {
        Append(block);
        return block;
    }

    /// <summary>Adds blocks in source order and binds the resulting object tree once.</summary>
    /// <param name="blocks">Blocks to append. Enumeration and null validation finish before the document changes.</param>
    /// <returns>A read-only snapshot of the added blocks in source order.</returns>
    public IReadOnlyList<IMarkdownBlock> AddRange(IEnumerable<IMarkdownBlock> blocks) {
        ArgumentNullException.ThrowIfNull(blocks);
        IMarkdownBlock[] added = blocks.ToArray();
        if (Array.IndexOf(added, null) >= 0) throw new ArgumentException("Markdown blocks cannot contain null entries.", nameof(blocks));
        AppendBlocks(added);
        return Array.AsReadOnly(added);
    }

    /// <summary>Adds blocks a converter created, without the snapshot <see cref="AddRange"/> returns.</summary>
    internal void AppendBlocks(IReadOnlyList<IMarkdownBlock> added) {
        CompletePendingBinding();
        // Only the first append sizes the list exactly; doing so for each of many would copy it every time.
        if (BoundBlocks.Count == 0 && BoundBlocks.Capacity < added.Count) BoundBlocks.Capacity = added.Count;
        for (int i = 0; i < added.Count; i++) {
            IMarkdownBlock block = added[i];
            if (block is IFrontMatterMarkdownBlock frontMatter) {
                _frontMatter = frontMatter;
            } else {
                BoundBlocks.Add(block);
                _lastBlock = block;
            }
        }
        ClearParseOwnedState();
        MarkdownObjectTreeBinder.BindDocument(this);
    }

    private MarkdownDocument Append(IMarkdownBlock block) {
        ArgumentNullException.ThrowIfNull(block);
        CompletePendingBinding();
        if (block is IFrontMatterMarkdownBlock frontMatter) {
            _frontMatter = frontMatter;
        } else {
            BoundBlocks.Add(block);
            _lastBlock = block;
        }
        ClearParseOwnedState();
        if (block is IFrontMatterMarkdownBlock || !TryBindAppendedBlockNow(block)) {
            RequestObjectTreeBinding();
        }

        return this;
    }
}
