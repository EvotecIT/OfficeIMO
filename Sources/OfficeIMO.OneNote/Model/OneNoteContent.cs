namespace OfficeIMO.OneNote;

/// <summary>
/// Logical kind of a typed OneNote page element.
/// </summary>
public enum OneNoteElementKind {
    /// <summary>Unknown or opaque content.</summary>
    Unknown = 0,
    /// <summary>An outline container.</summary>
    Outline = 1,
    /// <summary>A rich-text paragraph.</summary>
    Paragraph = 2,
    /// <summary>A table.</summary>
    Table = 3,
    /// <summary>An image.</summary>
    Image = 4,
    /// <summary>An embedded file.</summary>
    EmbeddedFile = 5,
    /// <summary>Ink or handwriting data.</summary>
    Ink = 6,
    /// <summary>Mathematical content.</summary>
    Math = 7,
    /// <summary>Audio or video recording content.</summary>
    Media = 8
}

/// <summary>
/// Base class for typed page elements.
/// </summary>
[PowerForge.Fluent.Fluent]
public abstract class OneNoteElement {
    /// <summary>Object identifier within the revision store. Serialization assigns and retains an identity for new content.</summary>
    public OneNoteExtendedGuid? Id { get; set; }

    /// <summary>Logical content kind.</summary>
    public abstract OneNoteElementKind Kind { get; }

    /// <summary>Optional absolute or parent-relative layout.</summary>
    public OneNoteLayout? Layout { get; set; }

    /// <summary>Author metadata associated with this element.</summary>
    public OneNoteAuthor? Author { get; set; }

    private readonly List<OneNoteTag> _tags = new List<OneNoteTag>();
    /// <summary>Note tags associated with this element.</summary>
    public IReadOnlyList<OneNoteTag> Tags => _tags;
    internal List<OneNoteTag> TagList => _tags;

    /// <summary>Adds an item to <see cref="Tags"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="tag">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Tag")]
    public OneNoteTag AddTag(OneNoteTag tag, int? index = null) => OneNoteChildList.Add(_tags, tag, index, nameof(tag));
    /// <summary>Removes an item from <see cref="Tags"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveTag(OneNoteTag tag) => OneNoteChildList.Remove(_tags, tag, nameof(tag));

    /// <summary>Unknown properties preserved in encoded source order.</summary>
    public IReadOnlyList<OneNoteOpaqueProperty> UnknownProperties => UnknownPropertyList;

    internal List<OneNoteOpaqueProperty> UnknownPropertyList { get; } = new List<OneNoteOpaqueProperty>();
}

/// <summary>
/// Placement and size of a OneNote element.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteLayout {
    internal double? XHalfInches { get; set; }

    /// <summary>Horizontal offset from the parent or page.</summary>
    public OfficeLength? X { get => OneNoteUnits.FromHalfInches(XHalfInches); set => XHalfInches = OneNoteUnits.ToHalfInches(value); }

    internal double? YHalfInches { get; set; }

    /// <summary>Vertical offset from the parent or page.</summary>
    public OfficeLength? Y { get => OneNoteUnits.FromHalfInches(YHalfInches); set => YHalfInches = OneNoteUnits.ToHalfInches(value); }

    internal double? WidthHalfInches { get; set; }

    /// <summary>Layout width.</summary>
    public OfficeLength? Width { get => OneNoteUnits.FromHalfInches(WidthHalfInches); set => WidthHalfInches = OneNoteUnits.ToHalfInches(value); }

    internal double? HeightHalfInches { get; set; }

    /// <summary>Layout height.</summary>
    public OfficeLength? Height { get => OneNoteUnits.FromHalfInches(HeightHalfInches); set => HeightHalfInches = OneNoteUnits.ToHalfInches(value); }

    /// <summary>Whether the element uses a tight layout.</summary>
    public bool? Tight { get; set; }

    /// <summary>Whether the element is placed in right-to-left reading order.</summary>
    public bool? RightToLeft { get; set; }

    internal double? MinimumWidthHalfInches { get; set; }

    /// <summary>Minimum outline width.</summary>
    public OfficeLength? MinimumWidth { get => OneNoteUnits.FromHalfInches(MinimumWidthHalfInches); set => MinimumWidthHalfInches = OneNoteUnits.ToHalfInches(value); }

    /// <summary>Native alignment flags relative to the parent.</summary>
    public uint? AlignmentInParent { get; set; }

    /// <summary>Native self-alignment flags.</summary>
    public uint? AlignmentSelf { get; set; }

    /// <summary>Native collision-resolution priority.</summary>
    public uint? CollisionPriority { get; set; }

    /// <summary>Whether tight alignment is enabled.</summary>
    public bool? TightAlignment { get; set; }
}

/// <summary>
/// A freely positioned outline containing paragraphs, tables, and media.
/// </summary>
public sealed class OneNoteOutline : OneNoteElement {
    /// <inheritdoc />
    public override OneNoteElementKind Kind => OneNoteElementKind.Outline;

    internal List<double> IndentDistancesHalfInches { get; } = new List<double>();

    private readonly List<OneNoteElement> _children = new List<OneNoteElement>();
    /// <summary>Outline children in source order.</summary>
    public IReadOnlyList<OneNoteElement> Children => _children;
    internal List<OneNoteElement> ChildList => _children;

    /// <summary>Adds an item to <see cref="Children"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="child">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Child")]
    public OneNoteElement AddChild(OneNoteElement child, int? index = null) => OneNoteChildList.Add(_children, child, index, nameof(child));
    /// <summary>Removes an item from <see cref="Children"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveChild(OneNoteElement child) => OneNoteChildList.Remove(_children, child, nameof(child));

    /// <summary>Indentation of each outline level, first level first. Empty leaves OneNote's defaults. Setting the property copies the values.</summary>
    public IReadOnlyList<OfficeLength> IndentDistances {
        get => OneNoteUnits.FromHalfInchList(IndentDistancesHalfInches);
        set => OneNoteUnits.SetHalfInchList(IndentDistancesHalfInches, value, nameof(value));
    }

    internal double? ListSpacingHalfInches { get; set; }

    /// <summary>Distance between list bullets or numbers and their text (0.2 to 20).</summary>
    public OfficeLength? ListSpacing { get => OneNoteUnits.FromHalfInches(ListSpacingHalfInches); set => ListSpacingHalfInches = OneNoteUnits.ToHalfInches(value); }

    /// <summary>Marks a semantic container that must be emitted as an MS-ONE outline-element wrapper.</summary>
    internal bool IsOutlineElementWrapper { get; set; }

    /// <summary>List metadata carried by a preserved nonparagraph outline-element wrapper.</summary>
    internal OneNoteListFormat? WrapperList { get; set; }
}

/// <summary>
/// A rich-text paragraph and its nested outline elements.
/// </summary>
public sealed class OneNoteParagraph : OneNoteElement {
    /// <inheritdoc />
    public override OneNoteElementKind Kind => OneNoteElementKind.Paragraph;

    private readonly List<OneNoteTextRun> _runs = new List<OneNoteTextRun>();
    /// <summary>Formatted text runs in source order.</summary>
    public IReadOnlyList<OneNoteTextRun> Runs => _runs;
    internal List<OneNoteTextRun> RunList => _runs;

    /// <summary>Adds an item to <see cref="Runs"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="run">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Run")]
    public OneNoteTextRun AddRun(OneNoteTextRun run, int? index = null) => OneNoteChildList.Add(_runs, run, index, nameof(run));
    /// <summary>Removes an item from <see cref="Runs"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveRun(OneNoteTextRun run) => OneNoteChildList.Remove(_runs, run, nameof(run));

    /// <summary>Appends a structured inline mathematical expression.</summary>
    public OneNoteTextRun AddMath(OfficeIMO.Drawing.OfficeMathExpression expression) {
        var run = new OneNoteTextRun().SetMathExpression(expression);
        _runs.Add(run);
        return run;
    }

    /// <summary>Optional list marker metadata.</summary>
    public OneNoteListFormat? List { get; set; }

    /// <summary>Paragraph formatting.</summary>
    public OneNoteParagraphStyle Style { get; } = new OneNoteParagraphStyle();

    private readonly List<OneNoteElement> _children = new List<OneNoteElement>();
    /// <summary>Nested outline elements under this paragraph.</summary>
    public IReadOnlyList<OneNoteElement> Children => _children;
    internal List<OneNoteElement> ChildList => _children;

    /// <summary>Adds an item to <see cref="Children"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="child">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Child")]
    public OneNoteElement AddChild(OneNoteElement child, int? index = null) => OneNoteChildList.Add(_children, child, index, nameof(child));
    /// <summary>Removes an item from <see cref="Children"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveChild(OneNoteElement child) => OneNoteChildList.Remove(_children, child, nameof(child));

    internal OneNoteExtendedGuid? ContentObjectId { get; set; }
}

/// <summary>
/// A formatted text run.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteTextRun {
    internal OneNoteMathInlineDescriptor? MathDescriptor { get; set; }
    internal OfficeIMO.Drawing.OfficeMathExpression? PreservedMathExpression { get; set; }
    internal IReadOnlyList<OneNoteTextRun>? PreservedNativeMathRuns { get; set; }

    /// <summary>Unicode run text.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>
    /// Optional structured inline mathematical expression. The reusable expression tree is owned by
    /// OfficeIMO.Drawing; OneNote maps it to and from the native rich-text math grammar.
    /// </summary>
    public OfficeIMO.Drawing.OfficeMathExpression? MathExpression { get; set; }

    /// <summary>Assigns a structured inline mathematical expression and its readable text projection.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal OneNoteTextRun SetMathExpression(OfficeIMO.Drawing.OfficeMathExpression expression) {
        MathExpression = expression ?? throw new ArgumentNullException(nameof(expression));
        PreservedMathExpression = null;
        PreservedNativeMathRuns = null;
        Text = expression.ToPlainText();
        Style.IsMath = true;
        return this;
    }

    /// <summary>Run formatting.</summary>
    public OneNoteTextStyle Style { get; } = new OneNoteTextStyle();

    /// <summary>Transforms the stored run text while preserving its native formatting, hyperlink, and opaque properties.</summary>
    public OneNoteTextRun TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
        if (MathExpression == null) {
            Text = OfficeIMO.Drawing.OfficeTextCaseTransformer.Apply(Text, textCase, culture);
            return this;
        }

        OfficeIMO.Drawing.OfficeMathExpression transformed = MathExpression.TransformTextCase(textCase, culture);
        if (!MathExpression.Equals(transformed)) {
            MathExpression = transformed;
            if (PreservedNativeMathRuns != null && PreservedNativeMathRuns.Count > 0) {
                IReadOnlyList<string> transformedSegments = OfficeIMO.Drawing.OfficeTextCaseTransformer.ApplySegments(
                    PreservedNativeMathRuns.Select(run => run.Text).ToArray(),
                    textCase,
                    culture);
                var transformedNativeRuns = new OneNoteTextRun[PreservedNativeMathRuns.Count];
                for (int index = 0; index < PreservedNativeMathRuns.Count; index++) {
                    transformedNativeRuns[index] = OneNoteMathRunPreservation.Clone(PreservedNativeMathRuns[index]);
                    transformedNativeRuns[index].Text = transformedSegments[index];
                }
                PreservedMathExpression = transformed;
                PreservedNativeMathRuns = transformedNativeRuns;
            } else {
                PreservedMathExpression = null;
            }
        }
        Text = MathExpression.ToPlainText();
        return this;
    }

    /// <summary>Optional hyperlink URI.</summary>
    public string? Hyperlink { get; set; }

    /// <summary>Whether the hyperlink is protected from editing.</summary>
    public bool HyperlinkProtected { get; set; }

    /// <summary>Unknown run properties preserved in encoded source order.</summary>
    public IReadOnlyList<OneNoteOpaqueProperty> UnknownProperties => UnknownPropertyList;

    internal List<OneNoteOpaqueProperty> UnknownPropertyList { get; } = new List<OneNoteOpaqueProperty>();

    internal OneNoteExtendedGuid? StyleObjectId { get; set; }
}

/// <summary>
/// Character formatting for a text run.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteTextStyle {
    /// <summary>Font family.</summary>
    public string? FontFamily { get; set; }

    internal double? FontSizePoints { get; set; }

    /// <summary>Font size.</summary>
    public OfficeLength? FontSize { get => OneNoteUnits.FromPoints(FontSizePoints); set => FontSizePoints = OneNoteUnits.ToPoints(value); }

    /// <summary>Font color encoded as ARGB.</summary>
    public OfficeColor? Color { get => _color; set => _color = value?.Resolve(OfficeTheme.Default); }
    private OfficeColor? _color;

    /// <summary>Highlight color encoded as ARGB.</summary>
    public OfficeColor? HighlightColor { get => _highlightColor; set => _highlightColor = value?.Resolve(OfficeTheme.Default); }
    private OfficeColor? _highlightColor;

    /// <summary>Whether bold formatting is active.</summary>
    public bool? Bold { get; set; }

    /// <summary>Whether italic formatting is active.</summary>
    public bool? Italic { get; set; }

    /// <summary>Whether underline formatting is active.</summary>
    public bool? Underline { get; set; }

    /// <summary>Whether strikethrough formatting is active.</summary>
    public bool? Strikethrough { get; set; }

    /// <summary>Whether superscript formatting is active.</summary>
    public bool? Superscript { get; set; }

    /// <summary>Whether subscript formatting is active.</summary>
    public bool? Subscript { get; set; }

    /// <summary>LCID language identifier.</summary>
    public uint? LanguageId { get; set; }

    /// <summary>Whether OneNote marks this run as mathematical content.</summary>
    public bool? IsMath { get; set; }

    /// <summary>Whether the run is hidden text.</summary>
    public bool? Hidden { get; set; }
}

/// <summary>
/// Paragraph alignment and spacing.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteParagraphStyle {
    internal OneNoteExtendedGuid? ObjectId { get; set; }

    /// <summary>Named paragraph style identifier.</summary>
    public string? StyleId { get; set; }

    private OfficeAlignment? _alignment;

    /// <summary>
    /// Horizontal alignment. OneNote stores left, center, right and justified paragraphs, so
    /// <see cref="OfficeAlignment.Start"/> becomes <see cref="OfficeAlignment.Left"/>, <see cref="OfficeAlignment.End"/>
    /// becomes <see cref="OfficeAlignment.Right"/> and <see cref="OfficeAlignment.Distribute"/> becomes <see cref="OfficeAlignment.Justify"/>.
    /// </summary>
    public OfficeAlignment? Alignment {
        get => _alignment;
        set => _alignment = value switch {
            OfficeAlignment.Start => OfficeAlignment.Left,
            OfficeAlignment.End => OfficeAlignment.Right,
            OfficeAlignment.Distribute => OfficeAlignment.Justify,
            _ => value
        };
    }

    internal double? SpaceBeforeHalfInches { get; set; }

    /// <summary>Space before the paragraph.</summary>
    public OfficeLength? SpacingBefore { get => OneNoteUnits.FromHalfInches(SpaceBeforeHalfInches); set => SpaceBeforeHalfInches = OneNoteUnits.ToHalfInches(value); }

    internal double? SpaceAfterHalfInches { get; set; }

    /// <summary>Space after the paragraph.</summary>
    public OfficeLength? SpacingAfter { get => OneNoteUnits.FromHalfInches(SpaceAfterHalfInches); set => SpaceAfterHalfInches = OneNoteUnits.ToHalfInches(value); }

    internal double? ExactLineSpacingHalfInches { get; set; }

    /// <summary>Exact line spacing.</summary>
    public OfficeLength? ExactLineSpacing { get => OneNoteUnits.FromHalfInches(ExactLineSpacingHalfInches); set => ExactLineSpacingHalfInches = OneNoteUnits.ToHalfInches(value); }
}

/// <summary>
/// List marker metadata for a paragraph.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteListFormat {
    /// <summary>Largest zero-based list level representable by the native one-byte child-level property.</summary>
    public const int MaxLevel = byte.MaxValue - 1;

    internal OneNoteExtendedGuid? ObjectId { get; set; }

    /// <summary>Whether the list is ordered.</summary>
    public bool Ordered { get; set; }

    /// <summary>MS-ONE number-list format value.</summary>
    public uint? Format { get; set; }

    /// <summary>Zero-based nesting level. Native writing accepts values from 0 through <see cref="MaxLevel"/>.</summary>
    public int Level { get; set; }

    /// <summary>Whether numbering restarts at this item.</summary>
    public bool Restart { get; set; }

    /// <summary>Displayed list index when available.</summary>
    public int? DisplayIndex { get; set; }

    /// <summary>Bullet or number font.</summary>
    public string? FontFamily { get; set; }

    internal double? SpacingHalfInches { get; set; }

    /// <summary>Distance between the bullet or number and the item's text (0.2 to 20).</summary>
    public OfficeLength? Spacing { get => OneNoteUnits.FromHalfInches(SpacingHalfInches); set => SpacingHalfInches = OneNoteUnits.ToHalfInches(value); }
}

/// <summary>
/// A OneNote table.
/// </summary>
public sealed class OneNoteTable : OneNoteElement {
    /// <inheritdoc />
    public override OneNoteElementKind Kind => OneNoteElementKind.Table;

    internal List<double> ColumnWidthsHalfInches { get; } = new List<double>();

    /// <summary>Whether table borders are visible.</summary>
    public bool BordersVisible { get; set; }

    /// <summary>Column widths. Setting the property copies the values.</summary>
    public IReadOnlyList<OfficeLength> ColumnWidths {
        get => OneNoteUnits.FromHalfInchList(ColumnWidthsHalfInches);
        set => OneNoteUnits.SetHalfInchList(ColumnWidthsHalfInches, value, nameof(value));
    }

    private List<bool> _lockedColumns = new List<bool>();

    /// <summary>
    /// Columns whose widths are locked and do not resize to fit content, by column index. Empty means no column is locked.
    /// Setting the property copies the values.
    /// </summary>
    public IReadOnlyList<bool> LockedColumns {
        get => _lockedColumns;
        set => _lockedColumns = new List<bool>(value ?? throw new ArgumentNullException(nameof(value)));
    }

    internal List<bool> LockedColumnList => _lockedColumns;

    private readonly List<OneNoteTableRow> _rows = new List<OneNoteTableRow>();
    /// <summary>Table rows in source order.</summary>
    public IReadOnlyList<OneNoteTableRow> Rows => _rows;
    internal List<OneNoteTableRow> RowList => _rows;

    /// <summary>Adds an item to <see cref="Rows"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="row">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Row")]
    public OneNoteTableRow AddRow(OneNoteTableRow row, int? index = null) => OneNoteChildList.Add(_rows, row, index, nameof(row));
    /// <summary>Removes an item from <see cref="Rows"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveRow(OneNoteTableRow row) => OneNoteChildList.Remove(_rows, row, nameof(row));
}

/// <summary>
/// A row in a OneNote table.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteTableRow {
    internal OneNoteExtendedGuid? ObjectId { get; set; }

    private readonly List<OneNoteTableCell> _cells = new List<OneNoteTableCell>();
    /// <summary>Cells in source order.</summary>
    public IReadOnlyList<OneNoteTableCell> Cells => _cells;
    internal List<OneNoteTableCell> CellList => _cells;

    /// <summary>Adds an item to <see cref="Cells"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="cell">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Cell")]
    public OneNoteTableCell AddCell(OneNoteTableCell cell, int? index = null) => OneNoteChildList.Add(_cells, cell, index, nameof(cell));
    /// <summary>Removes an item from <see cref="Cells"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveCell(OneNoteTableCell cell) => OneNoteChildList.Remove(_cells, cell, nameof(cell));
}

/// <summary>
/// A cell in a OneNote table.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteTableCell {
    internal OneNoteExtendedGuid? ObjectId { get; set; }

    internal List<double> IndentDistancesHalfInches { get; } = new List<double>();

    /// <summary>Cell shading color encoded as ARGB.</summary>
    public OfficeColor? ShadingColor { get => _shadingColor; set => _shadingColor = value?.Resolve(OfficeTheme.Default); }
    private OfficeColor? _shadingColor;

    private readonly List<OneNoteElement> _content = new List<OneNoteElement>();
    /// <summary>Cell content in source order.</summary>
    public IReadOnlyList<OneNoteElement> Content => _content;
    internal List<OneNoteElement> ContentList => _content;

    /// <summary>Adds an item to <see cref="Content"/> at the end, or at <paramref name="index"/>.</summary>
    /// <param name="content">The item to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added item.</returns>
    [PowerForge.Fluent.FluentMutator("Content")]
    public OneNoteElement AddContent(OneNoteElement content, int? index = null) => OneNoteChildList.Add(_content, content, index, nameof(content));
    /// <summary>Removes an item from <see cref="Content"/>.</summary>
    /// <returns>True when the item was found and removed.</returns>
    public bool RemoveContent(OneNoteElement content) => OneNoteChildList.Remove(_content, content, nameof(content));

    /// <summary>Indentation of each outline level inside the cell. Empty leaves OneNote's defaults. Setting the property copies the values.</summary>
    public IReadOnlyList<OfficeLength> IndentDistances {
        get => OneNoteUnits.FromHalfInchList(IndentDistancesHalfInches);
        set => OneNoteUnits.SetHalfInchList(IndentDistancesHalfInches, value, nameof(value));
    }

    /// <summary>Unknown cell properties preserved in encoded source order.</summary>
    public IReadOnlyList<OneNoteOpaqueProperty> UnknownProperties => UnknownPropertyList;

    internal List<OneNoteOpaqueProperty> UnknownPropertyList { get; } = new List<OneNoteOpaqueProperty>();
}
