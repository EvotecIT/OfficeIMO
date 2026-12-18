using System.Collections.ObjectModel;
using OfficeIMO.Markdown;

namespace OfficeIMO.Markup;

/// <summary>
/// Office authoring profile used to validate profile-specific markup nodes.
/// </summary>
public enum OfficeMarkupProfile {
    /// <summary>Common Markdown-compatible content without Office-specific extensions.</summary>
    Common,
    /// <summary>PowerPoint presentation authoring profile.</summary>
    Presentation,
    /// <summary>Word document authoring profile.</summary>
    Document,
    /// <summary>Excel workbook authoring profile.</summary>
    Workbook
}

/// <summary>
/// Semantic node categories exposed by the unified OfficeIMO markup AST.
/// </summary>
public enum OfficeMarkupNodeKind {
    /// <summary>A heading with a level and text.</summary>
    Heading,
    /// <summary>A text paragraph.</summary>
    Paragraph,
    /// <summary>An ordered or unordered list.</summary>
    List,
    /// <summary>A fenced code block.</summary>
    Code,
    /// <summary>An image reference.</summary>
    Image,
    /// <summary>A table of text cells.</summary>
    Table,
    /// <summary>A diagram source block.</summary>
    Diagram,
    /// <summary>A presentation slide containing blocks.</summary>
    Slide,
    /// <summary>A document page break.</summary>
    PageBreak,
    /// <summary>A document section containing blocks.</summary>
    Section,
    /// <summary>A header or footer text block.</summary>
    HeaderFooter,
    /// <summary>A table-of-contents request.</summary>
    TableOfContents,
    /// <summary>A workbook sheet declaration.</summary>
    Sheet,
    /// <summary>A workbook cell range and its values.</summary>
    Range,
    /// <summary>A cell formula.</summary>
    Formula,
    /// <summary>A named workbook table.</summary>
    NamedTable,
    /// <summary>A chart definition.</summary>
    Chart,
    /// <summary>Formatting applied to a named target.</summary>
    Formatting,
    /// <summary>A positioned text box.</summary>
    TextBox,
    /// <summary>A column layout request.</summary>
    Columns,
    /// <summary>One column in a column layout.</summary>
    Column,
    /// <summary>A card with optional title and style.</summary>
    Card,
    /// <summary>An Office-aware directive not mapped to a built-in node type.</summary>
    Extension,
    /// <summary>Markdown retained without a semantic mapping.</summary>
    RawMarkdown
}

/// <summary>
/// Parser or validation diagnostic.
/// </summary>
public sealed class OfficeMarkupDiagnostic {
    /// <summary>Creates a diagnostic, optionally associated with a semantic node.</summary>
    public OfficeMarkupDiagnostic(OfficeDiagnosticSeverity severity, string message, OfficeMarkupNode? node = null)
        : this(severity, message, node, InferLossKind(severity)) {
    }

    /// <summary>Creates a diagnostic with an explicit fidelity-loss category.</summary>
    public OfficeMarkupDiagnostic(
        OfficeDiagnosticSeverity severity,
        string message,
        OfficeMarkupNode? node,
        OfficeConversionLossKind lossKind) {
        Severity = severity;
        Message = message ?? string.Empty;
        LossKind = severity == OfficeDiagnosticSeverity.Error && lossKind == OfficeConversionLossKind.None
            ? OfficeConversionLossKind.Failure
            : lossKind;
        Node = node;
    }

    /// <summary>Gets the impact assigned by the parser or validator.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Gets the diagnostic text; a null constructor value becomes empty.</summary>
    public string Message { get; }
    /// <summary>Gets the exact fidelity-loss category represented by the diagnostic.</summary>
    public OfficeConversionLossKind LossKind { get; }
    /// <summary>Gets the related node when one was supplied.</summary>
    public OfficeMarkupNode? Node { get; }

    private static OfficeConversionLossKind InferLossKind(OfficeDiagnosticSeverity severity) => severity switch {
        OfficeDiagnosticSeverity.Information => OfficeConversionLossKind.None,
        OfficeDiagnosticSeverity.Warning => OfficeConversionLossKind.Approximation,
        _ => OfficeConversionLossKind.Failure
    };
}

/// <summary>
/// Base semantic AST node. Nodes describe office intent, not a C# or PowerShell API call.
/// </summary>
[PowerForge.Fluent.Fluent]
public abstract class OfficeMarkupNode {
    private readonly Dictionary<string, string> _attributes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    private string? _sourceText;
    private IMarkdownBlock? _sourceMarkdownBlock;

    /// <summary>Initializes the node's semantic category.</summary>
    protected OfficeMarkupNode(OfficeMarkupNodeKind kind) {
        Kind = kind;
    }

    /// <summary>Gets the semantic category of this node.</summary>
    public OfficeMarkupNodeKind Kind { get; }
    /// <summary>Gets the case-insensitively keyed directive attributes. Use <see cref="SetAttribute"/> and <see cref="RemoveAttribute"/> to change them.</summary>
    public IReadOnlyDictionary<string, string> Attributes => _attributes;
    internal Dictionary<string, string> AttributeMap => _attributes;

    /// <summary>Sets a directive attribute, replacing any value with the same case-insensitive name.</summary>
    public void SetAttribute(string name, string value) {
        if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Attribute name is required.", nameof(name));
        _attributes[name] = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Removes a directive attribute.</summary>
    /// <returns><c>true</c> when the attribute was present.</returns>
    public bool RemoveAttribute(string name) => _attributes.Remove(name);
    /// <summary>Gets or sets the original markup for this node, when retained.</summary>
    /// <remarks>For parser-produced nodes, the getter may render a retained Markdown block on first access.</remarks>
    public string? SourceText {
        get {
            if (_sourceText == null && _sourceMarkdownBlock != null) {
                _sourceText = _sourceMarkdownBlock.RenderMarkdown();
                _sourceMarkdownBlock = null;
            }
            return _sourceText;
        }
        set {
            _sourceText = value;
            _sourceMarkdownBlock = null;
        }
    }

    internal void SetLazySourceText(IMarkdownBlock sourceMarkdownBlock) {
        _sourceText = null;
        _sourceMarkdownBlock = sourceMarkdownBlock ?? throw new ArgumentNullException(nameof(sourceMarkdownBlock));
    }
}

/// <summary>
/// Base class for block-level semantic nodes.
/// </summary>
public abstract class OfficeMarkupBlock : OfficeMarkupNode {
    /// <summary>Initializes a block with its semantic category.</summary>
    protected OfficeMarkupBlock(OfficeMarkupNodeKind kind) : base(kind) {
    }
}

/// <summary>Optional placement values retained as markup text for target-specific interpretation.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupPlacement {
    /// <summary>Gets or sets the horizontal-position expression.</summary>
    public string? X { get; set; }
    /// <summary>Gets or sets the vertical-position expression.</summary>
    public string? Y { get; set; }
    /// <summary>Gets or sets the width expression.</summary>
    public string? Width { get; set; }
    /// <summary>Gets or sets the height expression.</summary>
    public string? Height { get; set; }

    /// <summary>Gets whether any placement expression is nonblank.</summary>
    public bool HasValue =>
        !string.IsNullOrWhiteSpace(X)
        || !string.IsNullOrWhiteSpace(Y)
        || !string.IsNullOrWhiteSpace(Width)
        || !string.IsNullOrWhiteSpace(Height);
}

/// <summary>
/// Root semantic document produced by the markup parser.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupDocument {
    private readonly List<OfficeMarkupBlock> _blocks = new List<OfficeMarkupBlock>();

    /// <summary>Creates an empty semantic document for the selected authoring profile.</summary>
    public OfficeMarkupDocument(OfficeMarkupProfile profile) {
        Profile = profile;
    }

    /// <summary>Gets or sets the authoring profile used by validation and target-specific consumers.</summary>
    public OfficeMarkupProfile Profile { get; set; }
    /// <summary>
    /// Gets or sets the document's front matter: YAML between <c>---</c> lines or TOML between <c>+++</c> lines, read by
    /// <c>OfficeIMO.Markdown</c>. Read values with <see cref="FrontMatterBlock.TryGetValue{T}"/>,
    /// <see cref="FrontMatterBlock.FindEntry"/> or <see cref="FrontMatterBlock.Select"/>; keys match case-insensitively
    /// except in paths. <see langword="null"/> when the markup has none.
    /// </summary>
    public FrontMatterBlock? FrontMatter { get; set; }
    /// <summary>Gets the top-level block sequence. Use <see cref="AddBlock"/> and <see cref="RemoveBlock"/> to change it.</summary>
    public IReadOnlyList<OfficeMarkupBlock> Blocks => _blocks;
    internal List<OfficeMarkupBlock> BlockList => _blocks;

    /// <summary>Adds a block, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public OfficeMarkupBlock AddBlock(OfficeMarkupBlock block, int? index = null) => _blocks.AddChild(block, index, nameof(block));

    /// <summary>Removes a block.</summary>
    /// <returns><c>true</c> when the block was removed.</returns>
    public bool RemoveBlock(OfficeMarkupBlock block) => _blocks.Remove(block);

    /// <summary>Enumerates top-level blocks and blocks nested in slides, sections, lists or columns in depth-first order.</summary>
    public IEnumerable<OfficeMarkupBlock> DescendantsAndSelf() {
        for (int i = 0; i < _blocks.Count; i++) {
            foreach (var block in EnumerateBlock(_blocks[i])) {
                yield return block;
            }
        }
    }

    private static IEnumerable<OfficeMarkupBlock> EnumerateBlock(OfficeMarkupBlock block) {
        yield return block;

        IEnumerable<OfficeMarkupBlock>? children = null;
        if (block is OfficeMarkupSlideBlock slide) {
            children = slide.Blocks;
        } else if (block is OfficeMarkupSectionBlock section) {
            children = section.Blocks;
        } else if (block is OfficeMarkupListBlock list) {
            children = list.Items.SelectMany(item => item.Blocks);
        } else if (block is OfficeMarkupColumnBlock column) {
            children = column.Blocks;
        }

        if (children == null) {
            yield break;
        }

        foreach (var childBlock in children) {
            foreach (var child in EnumerateBlock(childBlock)) {
                yield return child;
            }
        }
    }
}

/// <summary>A semantic document and the diagnostics produced while parsing or validating it.</summary>
public sealed class OfficeMarkupParseResult {
    /// <summary>Creates a parse result, treating null diagnostics as an empty sequence.</summary>
    public OfficeMarkupParseResult(OfficeMarkupDocument document, IReadOnlyList<OfficeMarkupDiagnostic> diagnostics) {
        Document = document ?? throw new ArgumentNullException(nameof(document));
        Diagnostics = diagnostics ?? Array.Empty<OfficeMarkupDiagnostic>();
    }

    /// <summary>Gets the semantic document; its metadata and blocks remain mutable.</summary>
    public OfficeMarkupDocument Document { get; }
    /// <summary>Gets the supplied diagnostics or an empty sequence when null was supplied.</summary>
    public IReadOnlyList<OfficeMarkupDiagnostic> Diagnostics { get; }
    /// <summary>Gets whether any diagnostic has error severity.</summary>
    public bool HasErrors => Diagnostics.Any(d => d.Severity == OfficeDiagnosticSeverity.Error);
}

/// <summary>A heading with a level and text.</summary>
public sealed class OfficeMarkupHeadingBlock : OfficeMarkupBlock {
    /// <summary>Creates a heading; the supplied level is retained without normalization.</summary>
    public OfficeMarkupHeadingBlock(int level, string text) : base(OfficeMarkupNodeKind.Heading) {
        Level = level;
        Text = text ?? string.Empty;
    }

    /// <summary>Gets the supplied heading level.</summary>
    public int Level { get; }
    /// <summary>Gets the heading text, or an empty string when null was supplied.</summary>
    public string Text { get; }
}

/// <summary>A paragraph of markup text.</summary>
public sealed class OfficeMarkupParagraphBlock : OfficeMarkupBlock {
    /// <summary>Creates a paragraph, treating null text as empty.</summary>
    public OfficeMarkupParagraphBlock(string text) : base(OfficeMarkupNodeKind.Paragraph) {
        Text = text ?? string.Empty;
    }

    /// <summary>Gets the paragraph text.</summary>
    public string Text { get; }
}

/// <summary>An ordered or unordered list of semantic list items.</summary>
public sealed class OfficeMarkupListBlock : OfficeMarkupBlock {
    private readonly List<OfficeMarkupListItem> _items = new List<OfficeMarkupListItem>();

    /// <summary>Creates a list with its ordering flag and starting number.</summary>
    public OfficeMarkupListBlock(bool ordered, int start = 1) : base(OfficeMarkupNodeKind.List) {
        Ordered = ordered;
        Start = start;
    }

    /// <summary>Gets whether the list is ordered.</summary>
    public bool Ordered { get; }
    /// <summary>Gets the supplied starting number; unordered lists retain it too.</summary>
    public int Start { get; }
    /// <summary>Gets the list items. Use <see cref="AddItem"/> and <see cref="RemoveItem"/> to change them.</summary>
    public IReadOnlyList<OfficeMarkupListItem> Items => _items;
    internal List<OfficeMarkupListItem> ItemList => _items;

    /// <summary>Adds an item, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added item.</returns>
    public OfficeMarkupListItem AddItem(OfficeMarkupListItem item, int? index = null) => _items.AddChild(item, index);

    /// <summary>Removes an item.</summary>
    /// <returns><c>true</c> when the item was removed.</returns>
    public bool RemoveItem(OfficeMarkupListItem item) => _items.Remove(item);
}

/// <summary>A list item with optional task state and nested blocks.</summary>
public sealed class OfficeMarkupListItem {
    private readonly List<OfficeMarkupBlock> _blocks = new List<OfficeMarkupBlock>();

    /// <summary>Creates a list item, treating null text as empty.</summary>
    public OfficeMarkupListItem(string text, bool isTask = false, bool isChecked = false) {
        Text = text ?? string.Empty;
        IsTask = isTask;
        IsChecked = isChecked;
    }

    /// <summary>Gets the item's text.</summary>
    public string Text { get; }
    /// <summary>Gets whether the item represents a task.</summary>
    public bool IsTask { get; }
    /// <summary>Gets the supplied checked state.</summary>
    public bool IsChecked { get; }
    /// <summary>Gets the blocks nested under the item. Use <see cref="AddBlock"/> and <see cref="RemoveBlock"/> to change them.</summary>
    public IReadOnlyList<OfficeMarkupBlock> Blocks => _blocks;
    internal List<OfficeMarkupBlock> BlockList => _blocks;

    /// <summary>Adds a block, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public OfficeMarkupBlock AddBlock(OfficeMarkupBlock block, int? index = null) => _blocks.AddChild(block, index, nameof(block));

    /// <summary>Removes a block.</summary>
    /// <returns><c>true</c> when the block was removed.</returns>
    public bool RemoveBlock(OfficeMarkupBlock block) => _blocks.Remove(block);
}

/// <summary>A fenced code block with a language label and source content.</summary>
public sealed class OfficeMarkupCodeBlock : OfficeMarkupBlock {
    /// <summary>Creates a code block, treating null language or content as empty.</summary>
    public OfficeMarkupCodeBlock(string language, string content) : base(OfficeMarkupNodeKind.Code) {
        Language = language ?? string.Empty;
        Content = content ?? string.Empty;
    }

    /// <summary>Gets the supplied language label.</summary>
    public string Language { get; }
    /// <summary>Gets the code content.</summary>
    public string Content { get; }
}

/// <summary>An image reference with optional descriptive text, size values, and placement.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupImageBlock : OfficeMarkupBlock {
    /// <summary>Creates an image reference without loading the referenced content.</summary>
    public OfficeMarkupImageBlock(string source, string? alt = null, string? title = null, double? width = null, double? height = null)
        : base(OfficeMarkupNodeKind.Image) {
        Source = source ?? string.Empty;
        Alt = alt;
        Title = title;
        Width = width;
        Height = height;
    }

    /// <summary>Gets the image source string, or empty when null was supplied.</summary>
    public string Source { get; }
    /// <summary>Gets optional alternative text.</summary>
    public string? Alt { get; }
    /// <summary>Gets an optional image title.</summary>
    public string? Title { get; }
    /// <summary>Gets or sets the visible caption associated with an image.</summary>
    public string? Caption { get; set; }
    /// <summary>Gets an optional numeric width supplied by the parser or caller.</summary>
    public double? Width { get; }
    /// <summary>Gets an optional numeric height supplied by the parser or caller.</summary>
    public double? Height { get; }
    /// <summary>Gets or sets optional placement expressions for a target renderer.</summary>
    public OfficeMarkupPlacement? Placement { get; set; }
}

/// <summary>A table represented by header strings and rows of string cells.</summary>
public sealed class OfficeMarkupTableBlock : OfficeMarkupBlock {
    private List<string> _headers = new List<string>();
    private List<IReadOnlyList<string>> _rows = new List<IReadOnlyList<string>>();

    /// <summary>Creates an empty table.</summary>
    public OfficeMarkupTableBlock() : base(OfficeMarkupNodeKind.Table) {
    }

    /// <summary>Gets or sets the header cells. Setting it copies the cells.</summary>
    public IReadOnlyList<string> Headers {
        get => _headers;
        set => _headers = new List<string>(value ?? throw new ArgumentNullException(nameof(value)));
    }
    internal List<string> HeaderList => _headers;
    /// <summary>Gets or sets the rows of cells. Setting it copies the rows.</summary>
    public IReadOnlyList<IReadOnlyList<string>> Rows {
        get => _rows;
        set => _rows = OfficeMarkupCells.CopyRows(value, nameof(value));
    }
    internal List<IReadOnlyList<string>> RowList => _rows;
}

/// <summary>A diagram source block with a renderer hint.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupDiagramBlock : OfficeMarkupBlock {
    /// <summary>Creates a diagram block, treating null language or content as empty.</summary>
    public OfficeMarkupDiagramBlock(string language, string content) : base(OfficeMarkupNodeKind.Diagram) {
        Language = language ?? string.Empty;
        Content = content ?? string.Empty;
    }

    /// <summary>Gets the diagram language label.</summary>
    public string Language { get; }
    /// <summary>Gets the diagram source text.</summary>
    public string Content { get; }
    /// <summary>Gets or sets whether consumers should render the diagram as an image; defaults to true.</summary>
    public bool RenderAsImage { get; set; } = true;
    /// <summary>Gets or sets optional placement expressions for a target renderer.</summary>
    public OfficeMarkupPlacement? Placement { get; set; }
}

/// <summary>A presentation slide and its nested semantic blocks.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupSlideBlock : OfficeMarkupBlock {
    private readonly List<OfficeMarkupBlock> _blocks = new List<OfficeMarkupBlock>();

    /// <summary>Creates a slide with an optional title.</summary>
    public OfficeMarkupSlideBlock(string? title = null) : base(OfficeMarkupNodeKind.Slide) {
        Title = title;
    }

    /// <summary>Gets or sets the slide title.</summary>
    public string? Title { get; set; }
    /// <summary>Gets or sets the requested slide layout name.</summary>
    public string? Layout { get; set; }
    /// <summary>Gets or sets the associated presentation section name.</summary>
    public string? Section { get; set; }
    /// <summary>Gets or sets the transition expression for a target renderer.</summary>
    public string? Transition { get; set; }
    /// <summary>Gets the transition expression split into its effect and attributes, or null when the slide has none.</summary>
    public OfficeMarkupResolvedTransition? ResolvedTransition =>
        string.IsNullOrWhiteSpace(Transition) ? null : OfficeMarkupTransitionResolver.Parse(Transition);
    /// <summary>Gets or sets the slide background expression.</summary>
    public string? Background { get; set; }
    /// <summary>Gets or sets speaker-notes text.</summary>
    public string? Notes { get; set; }
    /// <summary>Gets or sets the slide's placement hint.</summary>
    public string? Placement { get; set; }
    /// <summary>Gets or sets an optional column-count hint.</summary>
    public int? Columns { get; set; }
    /// <summary>Gets the slide blocks. Use <see cref="AddBlock"/> and <see cref="RemoveBlock"/> to change them.</summary>
    public IReadOnlyList<OfficeMarkupBlock> Blocks => _blocks;
    internal List<OfficeMarkupBlock> BlockList => _blocks;

    /// <summary>Adds a block, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public OfficeMarkupBlock AddBlock(OfficeMarkupBlock block, int? index = null) => _blocks.AddChild(block, index, nameof(block));

    /// <summary>Removes a block.</summary>
    /// <returns><c>true</c> when the block was removed.</returns>
    public bool RemoveBlock(OfficeMarkupBlock block) => _blocks.Remove(block);
}

/// <summary>A document page-break request.</summary>
public sealed class OfficeMarkupPageBreakBlock : OfficeMarkupBlock {
    /// <summary>Creates a page-break block.</summary>
    public OfficeMarkupPageBreakBlock() : base(OfficeMarkupNodeKind.PageBreak) {
    }
}

/// <summary>A document section and its nested semantic blocks.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupSectionBlock : OfficeMarkupBlock {
    private readonly List<OfficeMarkupBlock> _blocks = new List<OfficeMarkupBlock>();

    /// <summary>Creates a section with an optional name.</summary>
    public OfficeMarkupSectionBlock(string? name = null) : base(OfficeMarkupNodeKind.Section) {
        Name = name;
    }

    /// <summary>Gets or sets the section name.</summary>
    public string? Name { get; set; }
    /// <summary>Gets or sets the requested page-size expression.</summary>
    public string? PageSize { get; set; }
    /// <summary>Gets or sets the requested page orientation.</summary>
    public string? Orientation { get; set; }
    /// <summary>Gets the section blocks. Use <see cref="AddBlock"/> and <see cref="RemoveBlock"/> to change them.</summary>
    public IReadOnlyList<OfficeMarkupBlock> Blocks => _blocks;
    internal List<OfficeMarkupBlock> BlockList => _blocks;

    /// <summary>Adds a block, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public OfficeMarkupBlock AddBlock(OfficeMarkupBlock block, int? index = null) => _blocks.AddChild(block, index, nameof(block));

    /// <summary>Removes a block.</summary>
    /// <returns><c>true</c> when the block was removed.</returns>
    public bool RemoveBlock(OfficeMarkupBlock block) => _blocks.Remove(block);
}

/// <summary>Text requested for a document header or footer.</summary>
public sealed class OfficeMarkupHeaderFooterBlock : OfficeMarkupBlock {
    /// <summary>Creates a header or footer block; blank kind becomes <c>header</c>.</summary>
    public OfficeMarkupHeaderFooterBlock(string kind, string text) : base(OfficeMarkupNodeKind.HeaderFooter) {
        HeaderFooterKind = string.IsNullOrWhiteSpace(kind) ? "header" : kind.Trim();
        Text = text ?? string.Empty;
    }

    /// <summary>Gets the supplied kind after trimming, or <c>header</c> for blank input.</summary>
    public string HeaderFooterKind { get; }
    /// <summary>Gets the text, or empty when null was supplied.</summary>
    public string Text { get; }
}

/// <summary>A table-of-contents request with optional level bounds and title.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupTableOfContentsBlock : OfficeMarkupBlock {
    /// <summary>Creates a table-of-contents block with no level bounds.</summary>
    public OfficeMarkupTableOfContentsBlock() : base(OfficeMarkupNodeKind.TableOfContents) {
    }

    /// <summary>Gets or sets the optional minimum heading level.</summary>
    public int? MinLevel { get; set; }
    /// <summary>Gets or sets the optional maximum heading level.</summary>
    public int? MaxLevel { get; set; }
    /// <summary>Gets or sets an optional heading for the table of contents.</summary>
    public string? Title { get; set; }
}

/// <summary>A workbook sheet declaration.</summary>
public sealed class OfficeMarkupSheetBlock : OfficeMarkupBlock {
    /// <summary>Creates a sheet; blank names become <c>Sheet1</c>.</summary>
    public OfficeMarkupSheetBlock(string name) : base(OfficeMarkupNodeKind.Sheet) {
        Name = string.IsNullOrWhiteSpace(name) ? "Sheet1" : name.Trim();
    }

    /// <summary>Gets the trimmed name, or <c>Sheet1</c> when blank was supplied.</summary>
    public string Name { get; }
}

/// <summary>A workbook range address and rows of cell values.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupRangeBlock : OfficeMarkupBlock {
    private List<IReadOnlyList<string>> _values = new List<IReadOnlyList<string>>();

    /// <summary>Creates a range block, treating a null address as empty.</summary>
    public OfficeMarkupRangeBlock(string address) : base(OfficeMarkupNodeKind.Range) {
        Address = address ?? string.Empty;
    }

    /// <summary>Gets the supplied cell-range address.</summary>
    public string Address { get; }
    /// <summary>Gets or sets an optional sheet name.</summary>
    public string? Sheet { get; set; }
    /// <summary>Gets or sets the rows of cell values. Setting it copies the rows.</summary>
    public IReadOnlyList<IReadOnlyList<string>> Values {
        get => _values;
        set => _values = OfficeMarkupCells.CopyRows(value, nameof(value));
    }
    internal List<IReadOnlyList<string>> ValueList => _values;
}

/// <summary>A formula expression associated with a workbook cell.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupFormulaBlock : OfficeMarkupBlock {
    /// <summary>Creates a formula block, treating null cell or expression values as empty.</summary>
    public OfficeMarkupFormulaBlock(string cell, string expression) : base(OfficeMarkupNodeKind.Formula) {
        Cell = cell ?? string.Empty;
        Expression = expression ?? string.Empty;
    }

    /// <summary>Gets the target cell address.</summary>
    public string Cell { get; }
    /// <summary>Gets the formula expression as supplied.</summary>
    public string Expression { get; }
    /// <summary>Gets or sets an optional sheet name.</summary>
    public string? Sheet { get; set; }
}

/// <summary>A named workbook table over a range.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupNamedTableBlock : OfficeMarkupBlock {
    /// <summary>Creates a named-table block, treating null name or range values as empty.</summary>
    public OfficeMarkupNamedTableBlock(string name, string range) : base(OfficeMarkupNodeKind.NamedTable) {
        Name = name ?? string.Empty;
        Range = range ?? string.Empty;
    }

    /// <summary>Gets the table name.</summary>
    public string Name { get; }
    /// <summary>Gets the table range expression.</summary>
    public string Range { get; }
    /// <summary>Gets or sets whether the first row is a header; defaults to true.</summary>
    public bool HasHeader { get; set; } = true;
}

/// <summary>A chart request with optional source range or inline data.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupChartBlock : OfficeMarkupBlock {
    private readonly List<IReadOnlyList<string>> _data = new List<IReadOnlyList<string>>();

    /// <summary>Creates a chart; blank chart types become <c>column</c>.</summary>
    /// <param name="chartTypeText">Chart type as written in the source, such as <c>column</c>, <c>stacked-bar</c> or <c>pie</c>.</param>
    public OfficeMarkupChartBlock(string chartTypeText) : base(OfficeMarkupNodeKind.Chart) {
        ChartTypeText = string.IsNullOrWhiteSpace(chartTypeText) ? "column" : chartTypeText.Trim();
        Type = OfficeMarkupChartKindResolver.TryResolve(ChartTypeText);
    }

    /// <summary>Gets the chart type, or null when <see cref="ChartTypeText"/> names a type the renderers do not know (they draw columns).</summary>
    public OfficeChartType? Type { get; }
    /// <summary>Gets the trimmed chart type as written in the source, or <c>column</c> for blank input.</summary>
    public string ChartTypeText { get; }
    /// <summary>Gets or sets an optional chart title.</summary>
    public string? Title { get; set; }
    /// <summary>Gets or sets an optional chart data-source expression.</summary>
    public string? Source { get; set; }
    /// <summary>Gets or sets an optional sheet name.</summary>
    public string? Sheet { get; set; }
    /// <summary>Gets or sets optional placement expressions for a target renderer.</summary>
    public OfficeMarkupPlacement? Placement { get; set; }
    /// <summary>Gets the inline chart-data rows.</summary>
    public IReadOnlyList<IReadOnlyList<string>> Data => _data;

    /// <summary>Adds a row of inline chart data.</summary>
    /// <param name="cells">Row cells: the category followed by one value per series.</param>
    public void AddDataRow(IEnumerable<string> cells) {
        ArgumentNullException.ThrowIfNull(cells);
        _data.Add(cells.ToArray());
    }
}

/// <summary>Text requested in an optionally positioned text box.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupTextBoxBlock : OfficeMarkupBlock {
    /// <summary>Creates a text box, treating null text as empty.</summary>
    public OfficeMarkupTextBoxBlock(string text) : base(OfficeMarkupNodeKind.TextBox) {
        Text = text ?? string.Empty;
    }

    /// <summary>Gets the text-box content.</summary>
    public string Text { get; }
    /// <summary>Gets or sets an optional style name or expression.</summary>
    public string? Style { get; set; }
    /// <summary>Gets or sets optional placement expressions for a target renderer.</summary>
    public OfficeMarkupPlacement? Placement { get; set; }
}

/// <summary>A column-layout request with optional spacing and placement.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupColumnsBlock : OfficeMarkupBlock {
    /// <summary>Creates a column-layout block.</summary>
    public OfficeMarkupColumnsBlock() : base(OfficeMarkupNodeKind.Columns) {
    }

    /// <summary>Gets or sets the gap expression between columns.</summary>
    public string? Gap { get; set; }
    /// <summary>Gets or sets optional placement expressions for a target renderer.</summary>
    public OfficeMarkupPlacement? Placement { get; set; }
}

/// <summary>One column's kind, body text, and optional width.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupColumnBlock : OfficeMarkupBlock {
    private readonly List<OfficeMarkupBlock> _blocks = new List<OfficeMarkupBlock>();
    /// <summary>Creates a column; blank kinds become <c>column</c>.</summary>
    public OfficeMarkupColumnBlock(string columnKind, string body) : base(OfficeMarkupNodeKind.Column) {
        ColumnKind = string.IsNullOrWhiteSpace(columnKind) ? "column" : columnKind.Trim();
        Body = body ?? string.Empty;
    }

    /// <summary>Gets the trimmed kind, or <c>column</c> for blank input.</summary>
    public string ColumnKind { get; }
    /// <summary>Gets the column body, or empty when null was supplied.</summary>
    public string Body { get; }
    /// <summary>Gets the parsed body blocks, including caller-applied Markdown transforms.</summary>
    /// <remarks>Parser-produced blocks remain authoritative when empty. Manually constructed Body-only columns use default Markdown parsing.</remarks>
    public IReadOnlyList<OfficeMarkupBlock> Blocks => _blocks;
    internal List<OfficeMarkupBlock> BlockList => _blocks;

    /// <summary>Adds a block, or inserts it at <paramref name="index"/>.</summary>
    /// <returns>The added block.</returns>
    public OfficeMarkupBlock AddBlock(OfficeMarkupBlock block, int? index = null) => _blocks.AddChild(block, index, nameof(block));

    /// <summary>Removes a block.</summary>
    /// <returns><c>true</c> when the block was removed.</returns>
    public bool RemoveBlock(OfficeMarkupBlock block) => _blocks.Remove(block);
    // An empty transform result is different from an unparsed, manually authored Body.
    internal bool HasParsedBody { get; set; }
    /// <summary>Gets or sets an optional width expression.</summary>
    public string? Width { get; set; }
}

/// <summary>A card with body text and optional presentation hints.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupCardBlock : OfficeMarkupBlock {
    /// <summary>Creates a card, treating null body text as empty.</summary>
    public OfficeMarkupCardBlock(string body) : base(OfficeMarkupNodeKind.Card) {
        Body = body ?? string.Empty;
    }

    /// <summary>Gets the card body.</summary>
    public string Body { get; }
    /// <summary>Gets or sets an optional card title.</summary>
    public string? Title { get; set; }
    /// <summary>Gets or sets an optional style name or expression.</summary>
    public string? Style { get; set; }
    /// <summary>Gets or sets optional placement expressions for a target renderer.</summary>
    public OfficeMarkupPlacement? Placement { get; set; }
}

/// <summary>Formatting instructions for a named semantic target.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeMarkupFormattingBlock : OfficeMarkupBlock {
    /// <summary>Creates a formatting block, treating a null target as empty.</summary>
    public OfficeMarkupFormattingBlock(string target) : base(OfficeMarkupNodeKind.Formatting) {
        Target = target ?? string.Empty;
    }

    /// <summary>Gets the supplied target expression.</summary>
    public string Target { get; }
    /// <summary>Gets or sets an optional style name or expression.</summary>
    public string? Style { get; set; }
    /// <summary>Gets or sets an optional number-format expression.</summary>
    public string? NumberFormat { get; set; }
}

/// <summary>An unrecognized or extensible Office directive retained for downstream consumers.</summary>
public sealed class OfficeMarkupExtensionBlock : OfficeMarkupBlock {
    private readonly ReadOnlyDictionary<string, string> _readOnlyAttributes;

    /// <summary>Creates an extension block and snapshots the supplied attributes.</summary>
    public OfficeMarkupExtensionBlock(string command, IReadOnlyDictionary<string, string> attributes, string body)
        : base(OfficeMarkupNodeKind.Extension) {
        Command = command ?? string.Empty;
        Body = body ?? string.Empty;
        if (attributes != null) {
            foreach (var pair in attributes) {
                AttributeMap[pair.Key] = pair.Value;
            }
        }

        _readOnlyAttributes = new ReadOnlyDictionary<string, string>(new Dictionary<string, string>(AttributeMap, StringComparer.OrdinalIgnoreCase));
    }

    /// <summary>Gets the directive command, or empty when null was supplied.</summary>
    public string Command { get; }
    /// <summary>Gets the directive body, or empty when null was supplied.</summary>
    public string Body { get; }
    /// <summary>Gets the read-only snapshot of attributes supplied at construction.</summary>
    /// <remarks>The inherited <see cref="OfficeMarkupNode.Attributes"/> can still be changed through <see cref="OfficeMarkupNode.SetAttribute"/>.</remarks>
    public IReadOnlyDictionary<string, string> ExtensionAttributes => _readOnlyAttributes;
}

/// <summary>Markdown retained as text for a downstream renderer.</summary>
public sealed class OfficeMarkupRawMarkdownBlock : OfficeMarkupBlock {
    /// <summary>Creates a raw-Markdown block, treating null text as empty.</summary>
    public OfficeMarkupRawMarkdownBlock(string markdown) : base(OfficeMarkupNodeKind.RawMarkdown) {
        Markdown = markdown ?? string.Empty;
    }

    /// <summary>Gets the retained Markdown text.</summary>
    public string Markdown { get; }
}

internal static class OfficeMarkupCells {
    internal static List<IReadOnlyList<string>> CopyRows(IEnumerable<IReadOnlyList<string>>? rows, string parameterName) {
        if (rows == null) throw new ArgumentNullException(parameterName);
        var copy = new List<IReadOnlyList<string>>();
        foreach (var row in rows) {
            copy.Add((row ?? throw new ArgumentException("Rows cannot be null.", parameterName)).ToArray());
        }
        return copy;
    }
}
