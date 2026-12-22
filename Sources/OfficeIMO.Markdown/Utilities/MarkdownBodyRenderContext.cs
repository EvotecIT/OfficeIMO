namespace OfficeIMO.Markdown;

/// <summary>
/// Context available while rendering a markdown document body to HTML.
/// </summary>
public sealed class MarkdownBodyRenderContext {
    internal MarkdownBodyRenderContext(
        MarkdownDocument document,
        IReadOnlyList<IMarkdownBlock> blocks,
        MarkdownHtmlExportOptions options,
        MarkdownHeadingCatalog headingCatalog) {
        Document = document ?? throw new ArgumentNullException(nameof(document));
        Blocks = blocks;
        Options = options;
        HeadingCatalog = headingCatalog;
    }

    /// <summary>
    /// Document being rendered.
    /// </summary>
    public MarkdownDocument Document { get; }

    /// <summary>
    /// Top-level blocks being rendered for the current body.
    /// </summary>
    public IReadOnlyList<IMarkdownBlock> Blocks { get; }

    /// <summary>
    /// Active HTML rendering options.
    /// </summary>
    public MarkdownHtmlExportOptions Options { get; }

    internal MarkdownHeadingCatalog HeadingCatalog { get; }

    private MarkdownBodyRenderContext? _customRendererContext;

    /// <summary>This context with options that a block from outside this library may change without reaching the caller.</summary>
    internal MarkdownBodyRenderContext ForCustomRenderer() {
        if (_customRendererContext != null) return _customRendererContext;
        MarkdownHtmlExportOptions options = Options.ForCustomRenderer();
        return _customRendererContext = ReferenceEquals(options, Options) ? this : new MarkdownBodyRenderContext(Document, Blocks, options, HeadingCatalog);
    }

    /// <summary>
    /// Returns the zero-based index of a top-level block in <see cref="Blocks"/>, or <c>-1</c> when the block is not present.
    /// </summary>
    public int GetBlockIndex(IMarkdownBlock block) {
        if (block == null) {
            return -1;
        }

        for (int i = 0; i < Blocks.Count; i++) {
            if (ReferenceEquals(Blocks[i], block)) {
                return i;
            }
        }

        return -1;
    }

    /// <summary>
    /// Returns the resolved anchor id for a heading block within the current rendered body.
    /// </summary>
    public string GetHeadingAnchor(IMarkdownBlock heading) =>
        Options.AutoHeadingIdentifiers && heading is IHeadingMarkdownBlock headingBlock
            ? HeadingCatalog.GetHeadingAnchor(headingBlock)
            : string.Empty;

    /// <summary>
    /// Returns the anchor id of the nearest preceding heading according to the supplied TOC options,
    /// or <c>null</c> when no heading title should be associated with the specified block index.
    /// </summary>
    public string? GetPrecedingHeadingAnchor(int blockIndex, MarkdownTocOptions options) =>
        HeadingCatalog.GetPrecedingHeadingAnchor(Blocks, blockIndex, options ?? new MarkdownTocOptions());

    /// <summary>
    /// Builds TOC-style heading entries relative to a specific top-level block index using the supplied TOC options.
    /// </summary>
    public IReadOnlyList<TocBlock.Entry> BuildTocEntries(int blockIndex, MarkdownTocOptions options, string? titleAnchor = null) =>
        HeadingCatalog.BuildTocEntries(Blocks, blockIndex, options ?? new MarkdownTocOptions(), titleAnchor);

    /// <summary>
    /// Renders a block through the active HTML render dispatcher, including syntax-kind and type-targeted overrides.
    /// Contextual custom container blocks should use this for child blocks instead of calling <see cref="IMarkdownBlock.RenderHtml"/> directly.
    /// </summary>
    public string RenderBlock(IMarkdownBlock block) =>
        MarkdownBlockRenderDispatcher.RenderHtml(block, this);

    /// <summary>
    /// Encodes text content with the active HTML escaping policy.
    /// </summary>
    public string EncodeText(string? text) => HtmlTextEncoder.Encode(text, Options);

    /// <summary>
    /// Encodes a quoted HTML attribute value with the active HTML escaping policy.
    /// </summary>
    public string EncodeAttributeValue(string? value) => HtmlTextEncoder.Encode(value, Options);

    /// <summary>
    /// Encodes a URL-bearing HTML attribute value with the active URL and HTML escaping policy.
    /// </summary>
    public string EncodeUrlAttribute(string? url) => HtmlAttributeUrlEncoder.Encode(url, Options);

    /// <summary>
    /// Finds the final syntax-tree node associated with a parsed model object, or <c>null</c> for builder-only documents.
    /// </summary>
    public MarkdownSyntaxNode? FindSyntaxNode(object associatedObject) =>
        Document.AttachedParseResult?.FindFinalNodeForAssociatedObject(associatedObject);

    /// <summary>
    /// Creates a normalized source slice for the final syntax node associated with a parsed model object.
    /// </summary>
    public bool TryCreateSourceSlice(object associatedObject, out MarkdownSourceSlice slice) {
        var parseResult = Document.AttachedParseResult;
        if (parseResult == null) {
            slice = default;
            return false;
        }

        return parseResult.TryCreateSourceSlice(associatedObject, out slice);
    }

    /// <summary>
    /// Creates a normalized source slice for the supplied final syntax node.
    /// </summary>
    public bool TryCreateSourceSlice(MarkdownSyntaxNode syntaxNode, out MarkdownSourceSlice slice) {
        var parseResult = Document.AttachedParseResult;
        if (parseResult == null) {
            slice = default;
            return false;
        }

        return parseResult.TryCreateSourceSlice(syntaxNode, out slice);
    }

    /// <summary>
    /// Creates a normalized source slice for a token or field source span captured during parsing.
    /// </summary>
    public bool TryCreateSourceSlice(MarkdownSourceSpan sourceSpan, out MarkdownSourceSlice slice) {
        var parseResult = Document.AttachedParseResult;
        if (parseResult == null) {
            slice = default;
            return false;
        }

        return parseResult.TryCreateSourceSlice(sourceSpan, out slice);
    }

    /// <summary>
    /// Creates an original-input source slice for the final syntax node associated with a parsed model object.
    /// </summary>
    public bool TryCreateOriginalSourceSlice(object associatedObject, out MarkdownSourceSlice slice) {
        return TryCreateOriginalSourceSlice(associatedObject, out slice, out _);
    }

    /// <summary>
    /// Creates an original-input source slice for the final syntax node associated with a parsed model object.
    /// </summary>
    public bool TryCreateOriginalSourceSlice(
        object associatedObject,
        out MarkdownSourceSlice slice,
        out MarkdownOriginalSourceSliceFailureReason failureReason) {
        var parseResult = Document.AttachedParseResult;
        if (parseResult == null) {
            slice = default;
            failureReason = MarkdownOriginalSourceSliceFailureReason.OriginalMarkdownNotPreserved;
            return false;
        }

        return parseResult.TryCreateOriginalSourceSlice(associatedObject, out slice, out failureReason);
    }

    /// <summary>
    /// Creates an original-input source slice for the supplied final syntax node.
    /// </summary>
    public bool TryCreateOriginalSourceSlice(MarkdownSyntaxNode syntaxNode, out MarkdownSourceSlice slice) {
        return TryCreateOriginalSourceSlice(syntaxNode, out slice, out _);
    }

    /// <summary>
    /// Creates an original-input source slice for the supplied final syntax node.
    /// </summary>
    public bool TryCreateOriginalSourceSlice(
        MarkdownSyntaxNode syntaxNode,
        out MarkdownSourceSlice slice,
        out MarkdownOriginalSourceSliceFailureReason failureReason) {
        var parseResult = Document.AttachedParseResult;
        if (parseResult == null) {
            slice = default;
            failureReason = MarkdownOriginalSourceSliceFailureReason.OriginalMarkdownNotPreserved;
            return false;
        }

        return parseResult.TryCreateOriginalSourceSlice(syntaxNode, out slice, out failureReason);
    }

    /// <summary>
    /// Creates an original-input source slice for a token or field source span captured during parsing.
    /// </summary>
    public bool TryCreateOriginalSourceSlice(MarkdownSourceSpan sourceSpan, out MarkdownSourceSlice slice) {
        return TryCreateOriginalSourceSlice(sourceSpan, out slice, out _);
    }

    /// <summary>
    /// Creates an original-input source slice for a token or field source span captured during parsing.
    /// </summary>
    public bool TryCreateOriginalSourceSlice(
        MarkdownSourceSpan sourceSpan,
        out MarkdownSourceSlice slice,
        out MarkdownOriginalSourceSliceFailureReason failureReason) {
        var parseResult = Document.AttachedParseResult;
        if (parseResult == null) {
            slice = default;
            failureReason = MarkdownOriginalSourceSliceFailureReason.OriginalMarkdownNotPreserved;
            return false;
        }

        return parseResult.TryCreateOriginalSourceSlice(sourceSpan, out slice, out failureReason);
    }
}
