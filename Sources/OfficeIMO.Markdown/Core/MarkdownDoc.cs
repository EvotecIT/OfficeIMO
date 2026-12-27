using OfficeIMO.Core.Internal;

namespace OfficeIMO.Markdown;

/// <summary>
/// Root document container for Markdown blocks and syntax helpers.
/// Use <see cref="Add{T}(T)"/> to append and retain a typed block.
/// </summary>
public partial class MarkdownDocument : MarkdownObject {
    internal MarkdownDocument() { }
    /// <summary>Resolved heading metadata within a document.</summary>
    public sealed class HeadingInfo {
        /// <summary>The heading block.</summary>
        public HeadingBlock Block { get; }
        /// <summary>Heading level.</summary>
        public int Level => Block.Level;
        /// <summary>Plain-text heading text.</summary>
        public string Text => Block.Text;
        /// <summary>Resolved anchor id for the heading within this document.</summary>
        public string Anchor { get; }

        internal HeadingInfo(HeadingBlock block, string anchor) {
            Block = block ?? throw new ArgumentNullException(nameof(block));
            Anchor = anchor ?? string.Empty;
        }
    }

    private readonly List<IMarkdownBlock> _blockItems = new();
    private IMarkdownBlock? _lastBlock;
    private IFrontMatterMarkdownBlock? _frontMatter;
    private MarkdownParseInfo? _parseResult;

    /// <summary>The document was read with rules that let emphasis marks work between punctuation and CJK letters.</summary>
    internal bool ReadWithCjkFriendlyEmphasis { get; set; }

    // An address in the text is ordinary text to the reader of this document, not a link.
    internal bool ReadWithoutBareAddresses { get; set; }

    // A tag in the text is ordinary text to the reader of this document.
    internal bool ReadWithoutTags { get; set; }

    /// <summary>Makes room for a parse that expects about <paramref name="count"/> blocks.</summary>
    internal void ReserveBlocks(int count) {
        if (_blockItems.Capacity < count) _blockItems.Capacity = count;
    }

    /// <summary>Creates a new, empty Markdown document.</summary>
    public static MarkdownDocument Create(MarkdownCreateOptions? options = null) {
        MarkdownDocument document = options?.Template == null ? new MarkdownDocument() : Load(options.Template);
        document._filePath = null;
        return document;
    }

#pragma warning disable RS0026 // A required stream distinguishes this factory from path and in-memory creation.
    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    public static MarkdownDocument Create(System.IO.Stream stream, MarkdownCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }
#pragma warning restore RS0026

    /// <summary>Creates a Markdown document associated with a path, without writing the file.</summary>
    public static MarkdownDocument Create(string path, MarkdownCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        MarkdownDocument document = Create(options);
        document._filePath = System.IO.Path.GetFullPath(path);
        return document;
    }

    /// <summary>Rewrites the document using the provided rewriter.</summary>
    public MarkdownDocument Rewrite(MarkdownRewriter rewriter) {
        ArgumentNullException.ThrowIfNull(rewriter);

        return rewriter.Rewrite(this);
    }

    internal void ReplaceBlocks(IEnumerable<IMarkdownBlock>? blocks) {
        BoundBlocks.Clear();
        _lastBlock = null;
        ClearParseOwnedState();
        if (blocks == null) {
            MarkdownObjectTreeBinder.BindDocument(this);
            return;
        }

        foreach (var block in blocks) {
            if (block == null) {
                continue;
            }

            BoundBlocks.Add(block);
            _lastBlock = block;
        }

        MarkdownObjectTreeBinder.BindDocument(this);
    }

    internal void AttachParseResult(MarkdownParseInfo parseResult) {
        _parseResult = parseResult ?? throw new ArgumentNullException(nameof(parseResult));
    }

    // A parse without a syntax tree attaches no parse result, but still owns its abbreviation
    // definitions, which Markdown writing preserves.
    private IReadOnlyList<MarkdownAbbreviationDefinition>? _semanticAbbreviationDefinitions;

    internal void AttachSemanticAbbreviationDefinitions(IReadOnlyList<MarkdownAbbreviationDefinition> definitions) {
        _semanticAbbreviationDefinitions = definitions.Count == 0 ? null : definitions;
    }

    internal IReadOnlyList<MarkdownAbbreviationDefinition>? ParseOwnedAbbreviationDefinitions =>
        _parseResult?.AbbreviationDefinitions ?? _semanticAbbreviationDefinitions;

    internal void ClearSemanticAbbreviationDefinitions() => _semanticAbbreviationDefinitions = null;

    private void ClearParseOwnedState() {
        // Objects leaving the document keep the source information their parse gave them.
        EnsureSourceInformation();
        _parseResult = null;
        _semanticAbbreviationDefinitions = null;
    }

    /// <summary>Enumerates all document blocks depth-first, including front matter when present.</summary>
    public IEnumerable<IMarkdownBlock> DescendantsAndSelf() {
        MarkdownObjectTreeBinder.BindDocument(this);
        foreach (var block in TopLevelBlocks) {
            foreach (var descendant in EnumerateBlockAndDescendants(block)) {
                yield return descendant;
            }
        }
    }

    /// <summary>Enumerates top-level document blocks of the requested type.</summary>
    public IEnumerable<TBlock> TopLevelBlocksOfType<TBlock>() where TBlock : class, IMarkdownBlock {
        foreach (var block in TopLevelBlocks) {
            if (block is TBlock typedBlock) {
                yield return typedBlock;
            }
        }
    }

    /// <summary>Finds the first top-level document block of the requested type.</summary>
    public TBlock? FindFirstTopLevelBlockOfType<TBlock>() where TBlock : class, IMarkdownBlock {
        foreach (var block in TopLevelBlocks) {
            if (block is TBlock typedBlock) {
                return typedBlock;
            }
        }

        return null;
    }

    /// <summary>Checks whether the document has a top-level block of the requested type.</summary>
    public bool HasTopLevelBlockOfType<TBlock>() where TBlock : class, IMarkdownBlock =>
        FindFirstTopLevelBlockOfType<TBlock>() != null;

    /// <summary>Enumerates all document blocks of the requested type depth-first.</summary>
    public IEnumerable<TBlock> DescendantsOfType<TBlock>() where TBlock : class, IMarkdownBlock {
        foreach (var block in DescendantsAndSelf()) {
            if (block is TBlock typedBlock) {
                yield return typedBlock;
            }
        }
    }

    /// <summary>Finds the first document block of the requested type depth-first.</summary>
    public TBlock? FindFirstDescendantOfType<TBlock>() where TBlock : class, IMarkdownBlock {
        foreach (var block in DescendantsAndSelf()) {
            if (block is TBlock typedBlock) {
                return typedBlock;
            }
        }

        return null;
    }

    /// <summary>Checks whether the document has any block of the requested type depth-first.</summary>
    public bool HasDescendantOfType<TBlock>() where TBlock : class, IMarkdownBlock =>
        FindFirstDescendantOfType<TBlock>() != null;

    /// <summary>Enumerates all list items in document order, including nested items.</summary>
    public IEnumerable<ListItem> DescendantListItems() {
        MarkdownObjectTreeBinder.BindDocument(this);
        foreach (var block in TopLevelBlocks) {
            foreach (var item in EnumerateListItems(block)) {
                yield return item;
            }
        }
    }

    /// <summary>Enumerates all headings in document order, including nested headings.</summary>
    public IEnumerable<HeadingBlock> DescendantHeadings() {
        foreach (var block in DescendantsAndSelf()) {
            if (block is HeadingBlock heading) {
                yield return heading;
            }
        }
    }

    /// <summary>Enumerates all tables in document order, including nested tables.</summary>
    public IEnumerable<TableBlock> DescendantTables() {
        foreach (var block in DescendantsAndSelf()) {
            if (block is TableBlock table) {
                yield return table;
            }
        }
    }

    /// <summary>Enumerates all table rows in document order, including header rows and nested tables.</summary>
    public IEnumerable<TableRow> DescendantTableRows() {
        foreach (var table in DescendantTables()) {
            foreach (var row in table.EnumerateRows()) {
                yield return row;
            }
        }
    }

    /// <summary>Enumerates all table cells in document order, including header cells and nested tables.</summary>
    public IEnumerable<TableCell> DescendantTableCells() {
        foreach (var table in DescendantTables()) {
            foreach (var cell in table.EnumerateCells()) {
                yield return cell;
            }
        }
    }

    /// <summary>Gets the resolved anchor id for a heading within this document.</summary>
    public string GetHeadingAnchor(HeadingBlock heading) {
        ArgumentNullException.ThrowIfNull(heading);

        var (_, headingCatalog) = GetBlocksAndHeadingSlugs();
        return headingCatalog.GetHeadingAnchor(heading);
    }

    /// <summary>Returns resolved heading metadata in document order.</summary>
    public IReadOnlyList<HeadingInfo> GetHeadingInfos() {
        var headings = DescendantHeadings().ToArray();
        if (headings.Length == 0) {
            return Array.Empty<HeadingInfo>();
        }

        var (_, headingCatalog) = GetBlocksAndHeadingSlugs();
        var infos = new HeadingInfo[headings.Length];
        for (int i = 0; i < headings.Length; i++) {
            infos[i] = new HeadingInfo(headings[i], headingCatalog.GetHeadingAnchor(headings[i]));
        }
        return infos;
    }

    /// <summary>Finds the heading with the specified resolved anchor, if present.</summary>
    public HeadingInfo? FindHeadingByAnchor(string anchor) {
        if (string.IsNullOrWhiteSpace(anchor)) {
            return null;
        }

        var normalized = anchor.Trim();
        if (normalized.StartsWith("#", StringComparison.Ordinal)) {
            normalized = normalized.Substring(1);
        }

        var headings = GetHeadingInfos();
        for (int i = 0; i < headings.Count; i++) {
            if (string.Equals(headings[i].Anchor, normalized, StringComparison.Ordinal)) {
                return headings[i];
            }
        }

        return null;
    }

    /// <summary>Checks whether a heading with the specified resolved anchor is present.</summary>
    public bool HasHeadingAnchor(string anchor) => FindHeadingByAnchor(anchor) != null;

    /// <summary>Finds the first heading whose plain text matches the provided heading text.</summary>
    public HeadingInfo? FindHeading(string text, StringComparison comparison = StringComparison.OrdinalIgnoreCase) {
        if (string.IsNullOrEmpty(text)) {
            return null;
        }

        var headings = GetHeadingInfos();
        for (int i = 0; i < headings.Count; i++) {
            if (string.Equals(headings[i].Text, text, comparison)) {
                return headings[i];
            }
        }

        return null;
    }

    /// <summary>Checks whether a heading whose plain text matches the provided heading text is present.</summary>
    public bool HasHeading(string text, StringComparison comparison = StringComparison.OrdinalIgnoreCase) =>
        FindHeading(text, comparison) != null;

    /// <summary>Finds headings whose plain text matches the provided heading text.</summary>
    public IReadOnlyList<HeadingInfo> FindHeadings(string text, StringComparison comparison = StringComparison.OrdinalIgnoreCase) {
        if (string.IsNullOrEmpty(text)) {
            return Array.Empty<HeadingInfo>();
        }

        var headings = GetHeadingInfos();
        var matches = new List<HeadingInfo>();
        for (int i = 0; i < headings.Count; i++) {
            if (string.Equals(headings[i].Text, text, comparison)) {
                matches.Add(headings[i]);
            }
        }

        return matches;
    }

    /// <summary>Finds a front matter entry by key when the document header is present.</summary>
    public FrontMatterBlock.Entry? FindFrontMatterEntry(string key, StringComparison comparison = StringComparison.OrdinalIgnoreCase) =>
        DocumentHeader?.FindEntry(key, comparison);

    /// <summary>Checks whether the document header contains an entry with the specified key.</summary>
    public bool HasFrontMatterEntry(string key, StringComparison comparison = StringComparison.OrdinalIgnoreCase) =>
        DocumentHeader?.HasEntry(key, comparison) == true;

    /// <summary>
    /// Reads a top-level front matter scalar as <typeparamref name="T"/> through the YAML schema; see
    /// <see cref="FrontMatterBlock.TryGetValue{T}(string, out T)"/> for the supported types.
    /// </summary>
    /// <exception cref="NotSupportedException"><typeparamref name="T"/> is not a supported type.</exception>
    public bool TryGetFrontMatterValue<T>(string key, out T? value) {
        if (DocumentHeader != null && DocumentHeader.TryGetValue<T>(key, out value)) {
            return true;
        }

        value = default;
        return false;
    }

    private IReadOnlyList<IMarkdownBlock> BuildTopLevelBlocks() {
        MarkdownObjectTreeBinder.BindDocument(this);
        if (_frontMatter == null) {
            return BoundBlocks;
        }

        var blocks = new List<IMarkdownBlock>(BoundBlocks.Count + 1) {
            (IMarkdownBlock)_frontMatter
        };
        blocks.AddRange(BoundBlocks);
        return blocks;
    }

    private static IEnumerable<IMarkdownBlock> EnumerateBlockAndDescendants(IMarkdownBlock block) {
        yield return block;

        if (block is IMarkdownListBlock listBlock) {
            for (int i = 0; i < listBlock.ListItems.Count; i++) {
                var item = listBlock.ListItems[i];
                for (int j = 0; j < item.ChildBlocks.Count; j++) {
                    foreach (var descendant in EnumerateBlockAndDescendants(item.ChildBlocks[j])) {
                        yield return descendant;
                    }
                }
            }

            yield break;
        }

        if (block is IChildMarkdownBlockContainer container) {
            // Tables and definition lists build this list on every read.
            IReadOnlyList<IMarkdownBlock> children = container.ChildBlocks;
            for (int i = 0; i < children.Count; i++) {
                foreach (var descendant in EnumerateBlockAndDescendants(children[i])) {
                    yield return descendant;
                }
            }
        }
    }

    private static IEnumerable<ListItem> EnumerateListItems(IMarkdownBlock block) {
        if (block is IMarkdownListBlock listBlock) {
            for (int i = 0; i < listBlock.ListItems.Count; i++) {
                var item = listBlock.ListItems[i];
                yield return item;

                for (int j = 0; j < item.ChildBlocks.Count; j++) {
                    foreach (var descendant in EnumerateListItems(item.ChildBlocks[j])) {
                        yield return descendant;
                    }
                }
            }

            yield break;
        }

        if (block is IChildMarkdownBlockContainer container) {
            // Tables and definition lists build this list on every read.
            IReadOnlyList<IMarkdownBlock> children = container.ChildBlocks;
            for (int i = 0; i < children.Count; i++) {
                foreach (var descendant in EnumerateListItems(children[i])) {
                    yield return descendant;
                }
            }
        }
    }

    /// <summary>
    /// Sets YAML front matter from an anonymous object, a dictionary or another object's public properties; nested
    /// values become YAML mappings and sequences. See <see cref="FrontMatterBlock.FromObject(object)"/>.
    /// </summary>
    [System.Diagnostics.CodeAnalysis.RequiresUnreferencedCode("Uses reflection over an arbitrary runtime type. For NativeAOT, call FrontMatter<T> or pass a dictionary.")]
    public MarkdownDocument FrontMatter(object data) {
        CompletePendingBinding();
        _frontMatter = FrontMatterBlock.FromObject(data);
        MarkdownObjectTreeBinder.BindDocument(this);
        return this;
    }

    /// <summary>Sets YAML front matter from a type known at publish time. See <see cref="FrontMatterBlock.FromObject{T}(T)"/>.</summary>
    public MarkdownDocument FrontMatter<
        [System.Diagnostics.CodeAnalysis.DynamicallyAccessedMembers(System.Diagnostics.CodeAnalysis.DynamicallyAccessedMemberTypes.PublicProperties)] T>(T data) {
        CompletePendingBinding();
        _frontMatter = FrontMatterBlock.FromObject(data);
        MarkdownObjectTreeBinder.BindDocument(this);
        return this;
    }

    /// <summary>Sets the caption of the last block when it takes one (an image or code block).</summary>
    /// <exception cref="InvalidOperationException">The last block does not take a caption.</exception>
    public MarkdownDocument Caption(string caption) {
        CompletePendingBinding();
        if (_lastBlock is not ICaptionable captionable) {
            throw new InvalidOperationException("The last block does not take a caption. Captions apply to image and code blocks.");
        }
        captionable.Caption = caption;
        return this;
    }

    /// <summary>Returns rendered parts for advanced embedding (Head, Body, Css, Scripts).</summary>
    /// <remarks>The loss policy, size limit and report callback apply to the parts as they do to the text of a complete conversion.</remarks>
    public MarkdownHtmlParts ToHtmlParts(MarkdownHtmlExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        MarkdownHtmlExportOptions effective = MarkdownHtmlExportOptions.CreateEffective(options);
        return OfficeReportDelivery.Run(effective, (out OfficeConversionReport report) => {
            MarkdownHtmlParts parts = CollectFindings(effective, () => HtmlRenderer.RenderParts(this, effective), out OfficeConversionReport findings);
            OfficeConversionOutput.CompleteText(parts.Head + parts.Body + parts.Css + parts.Scripts, findings, effective, null, out report);
            return parts;
        });
    }

    internal (IReadOnlyList<IMarkdownBlock> Blocks, MarkdownHeadingCatalog HeadingCatalog) GetBlocksAndHeadingSlugs(
        MarkdownHeadingIdentifierStyle headingIdentifierStyle = MarkdownHeadingIdentifierStyle.OfficeIMO,
        System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var (realized, headingCatalog) = RealizeTocPlaceholders(headingIdentifierStyle, cancellationToken);
        return (realized, headingCatalog);
    }





    /// <summary>
    /// Adds a table of contents built from the document's headings when it is rendered, with a title heading above it
    /// when <see cref="MarkdownTocOptions.IncludeTitle"/> is set.
    /// </summary>
    /// <param name="options">Levels, title, scope, layout and placement, or null for the defaults.</param>
    /// <returns>The table of contents placeholder block.</returns>
    public IMarkdownBlock AddTableOfContents(MarkdownTocOptions? options = null) {
        MarkdownTocOptions opts = options ?? new MarkdownTocOptions();
        var placeholder = new TocPlaceholderBlock(opts, titleHeadingAlreadyInserted: opts.IncludeTitle);
        if (opts.IncludeTitle) {
            var heading = new HeadingBlock(opts.TitleLevel, opts.Title);
            if (opts.PlaceAtTop) {
                BoundBlocks.Insert(0, heading);
                BoundBlocks.Insert(1, placeholder);
            } else {
                BoundBlocks.Add(heading);
                BoundBlocks.Add(placeholder);
            }
        } else if (opts.PlaceAtTop) {
            BoundBlocks.Insert(0, placeholder);
        } else {
            BoundBlocks.Add(placeholder);
        }
        _lastBlock = placeholder;
        MarkdownObjectTreeBinder.BindDocument(this);
        return placeholder;
    }

    private (IReadOnlyList<IMarkdownBlock> Blocks, MarkdownHeadingCatalog HeadingCatalog) RealizeTocPlaceholders(
        MarkdownHeadingIdentifierStyle headingIdentifierStyle, System.Threading.CancellationToken cancellationToken) {
        // A snapshot of the blocks: an extension that adds blocks while the document is written
        // does not change what this pass renders.
        var realized = new System.Collections.Generic.List<IMarkdownBlock>(BoundBlocks);
        var headingCatalog = MarkdownHeadingCatalog.Create(realized, headingIdentifierStyle, cancellationToken);
        bool hasTocPlaceholder = false;
        for (int i = 0; i < realized.Count && !hasTocPlaceholder; i++) {
            hasTocPlaceholder = realized[i] is ITocPlaceholderMarkdownBlock;
        }

        if (!hasTocPlaceholder) {
            return (realized, headingCatalog);
        }

        // Placeholders are replaced below, so resolve anchors against the blocks as written.
        _ = headingCatalog.HeadingSlugs;
        // Replace placeholders with generated TOC blocks
        for (int i = 0; i < realized.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            if (realized[i] is ITocPlaceholderMarkdownBlock tocPlaceholder) {
                realized[i] = tocPlaceholder.RealizeToc(realized, i, headingCatalog);
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return (realized, headingCatalog);
    }

    private static string? RenderFrontMatter(IFrontMatterMarkdownBlock? frontMatter, MarkdownSaveOptions options) {
        if (frontMatter == null || options.FrontMatterRendering == MarkdownMetadataRenderingMode.Omit) {
            return null;
        }

        // Match the platform line ending used by the rest of the document when none is set.
        string text = frontMatter.RenderFrontMatter();
        return options.NewLine == null && Environment.NewLine != "\n" ? text.Replace("\n", Environment.NewLine) : text;
    }

    private static bool AppendParseOwnedAbbreviationDefinitions(
        StringBuilder sb,
        MarkdownParseInfo? parseResult,
        IReadOnlyList<MarkdownAbbreviationDefinition>? definitions,
        MarkdownSaveOptions options) {
        if (options.AbbreviationDefinitionRendering == MarkdownMetadataRenderingMode.Omit) {
            return false;
        }

        if (definitions == null || definitions.Count == 0) {
            return false;
        }

        var wroteDefinition = false;
        for (int i = 0; i < definitions.Count; i++) {
            var definition = definitions[i];
            if (definition == null
                || string.IsNullOrWhiteSpace(definition.Label)
                || definition.IsListItemDefinition) {
                continue;
            }

            sb.AppendLine(RenderAbbreviationDefinition(parseResult, definition));
            wroteDefinition = true;
        }

        return wroteDefinition;
    }

    private static string RenderAbbreviationDefinition(MarkdownParseInfo? parseResult, MarkdownAbbreviationDefinition definition) {
        if (parseResult != null
            && definition.SourceSpan.HasValue
            && parseResult.TryCreateSourceSlice(definition.SourceSpan.Value, out var slice)) {
            var sourceLine = slice.Text.TrimEnd('\r', '\n');
            if (!string.IsNullOrWhiteSpace(sourceLine)) {
                return sourceLine;
            }
        } else if (parseResult == null && definition.SourceLineText != null) {
            var sourceLine = definition.SourceLineText.TrimEnd('\r', '\n');
            if (!string.IsNullOrWhiteSpace(sourceLine)) {
                return sourceLine;
            }
        }

        return "*[" + definition.Label + "]: " + definition.Title;
    }

    private static string NormalizeLineEndings(string value, string lineEnding) {
        if (string.IsNullOrEmpty(value)) {
            return string.Empty;
        }

        var normalized = value.Replace("\r\n", "\n").Replace('\r', '\n');
        return lineEnding == "\n"
            ? normalized
            : normalized.Replace("\n", lineEnding);
    }
}
