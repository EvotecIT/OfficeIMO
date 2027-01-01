namespace OfficeIMO.Pdf;

/// <summary>
/// Describes layout options for rich paragraph rendering.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfParagraphStyle {
    /// <summary>Absolute page content bound to the first laid-out line, after pagination.</summary>
    internal PdfCanvasBlock? AnchoredCanvas { get; set; }
    /// <summary>The line below the text of a cell paragraph. Its room is part of the spacing after.</summary>
    internal PdfTableCellParagraphFrame? CellFrame { get; set; }
    /// <summary>Whether each line of a table cell's paragraph is stretched or condensed to the width of the cell.</summary>
    internal bool FitsCellWidth { get; set; }
    private readonly System.Collections.Generic.List<PdfTabStop> _tabStops = new();
    private double? _lineHeight;
    private global::OfficeIMO.OfficeLength? _fontSize;
    private global::OfficeIMO.OfficeLength _indentStart;
    private global::OfficeIMO.OfficeLength _indentEnd;
    private global::OfficeIMO.OfficeLength _firstLineIndent;
    private global::OfficeIMO.OfficeLength? _spacingBefore;
    private global::OfficeIMO.OfficeLength? _spacingAfter;
    private global::OfficeIMO.OfficeLength? _defaultTabStopWidth;
    private int _minimumOrphanLines;
    private int _minimumWidowLines;

    /// <summary>Physical fallback font size and empty-line font size. When null the writer uses the current default font size.</summary>
    public global::OfficeIMO.OfficeLength? FontSize {
        get => _fontSize;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(FontSize), "Paragraph font size must be a positive finite value.");
            _fontSize = value;
        }
    }

    private PdfStyleLineSpacing _spacing;

    /// <summary>Line spacing. When null the writer uses the default line height.</summary>
    public OfficeLineSpacing? LineSpacing {
        get => _spacing.Value;
        set => _spacing.Value = value;
    }

    /// <summary>Natural line height divided by font size for minimum line spacing. Defaults to 1.4.</summary>
    public double NaturalLineHeightMultiplier {
        get => _spacing.NaturalMultiplier;
        set => _spacing.NaturalMultiplier = value;
    }

    internal PdfLineSpacing? LayoutLineSpacing {
        get => _spacing.Layout;
        set => _spacing.Layout = value;
    }

    /// <summary>Imported line advance multiplier relative to the paragraph font size, used when <see cref="LineSpacing"/> is null.</summary>
    internal double? LineHeight {
        get => _lineHeight;
        set {
            ValidateOptionalPositiveFiniteValue(value, nameof(LineHeight), "Paragraph line height must be a positive finite value.");
            _lineHeight = value;
        }
    }
    /// <summary>Physical offset from the start edge of the paragraph frame, which is the left edge of the PDF page frame. Negative values extend text into the margin.</summary>
    public global::OfficeIMO.OfficeLength IndentStart {
        get => _indentStart;
        set {
            _indentStart = value;
        }
    }
    /// <summary>Physical offset from the end edge of the paragraph frame, which is the right edge of the PDF page frame. Negative values extend text into the margin.</summary>
    public global::OfficeIMO.OfficeLength IndentEnd {
        get => _indentEnd;
        set {
            _indentEnd = value;
        }
    }
    /// <summary>Physical additional indent for the first line. Negative values create a hanging indent relative to <see cref="IndentStart"/>. A tab in the hanging part of the line stops at the indent, so the text after it lines up with the wrapped lines.</summary>
    public global::OfficeIMO.OfficeLength FirstLineIndent {
        get => _firstLineIndent;
        set {
            _firstLineIndent = value;
        }
    }
    /// <summary>Physical space before the paragraph. When null the writer adds no space before.</summary>
    public global::OfficeIMO.OfficeLength? SpacingBefore {
        get => _spacingBefore;
        set {
            ValidateOptionalNonNegativeFiniteValue(value?.ToPoints(), nameof(SpacingBefore), "Paragraph spacing before must be a non-negative finite value.");
            _spacingBefore = value;
        }
    }
    /// <summary>Physical space after the paragraph. When null the writer uses the default paragraph spacing.</summary>
    public global::OfficeIMO.OfficeLength? SpacingAfter {
        get => _spacingAfter;
        set {
            ValidateOptionalNonNegativeFiniteValue(value?.ToPoints(), nameof(SpacingAfter), "Paragraph spacing after must be a non-negative finite value.");
            _spacingAfter = value;
        }
    }
    /// <summary>Physical default paragraph tab-stop width. When null the writer uses the Word-compatible half-inch default.</summary>
    public global::OfficeIMO.OfficeLength? DefaultTabStopWidth {
        get => _defaultTabStopWidth;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(DefaultTabStopWidth), "Paragraph default tab stop width must be a positive finite value.");
            _defaultTabStopWidth = value;
        }
    }
    /// <summary>Explicit physical paragraph tab stops relative to the paragraph text frame.</summary>
    public System.Collections.Generic.IReadOnlyList<PdfTabStop> TabStops => _tabStops;

    /// <summary>Overrides document whitespace handling for this paragraph. Null uses the document setting.</summary>
    public PdfTextWhitespaceMode? TextWhitespaceMode {
        get => _textWhitespaceMode;
        set {
            if (value.HasValue && (value.Value < PdfTextWhitespaceMode.Collapse || value.Value > PdfTextWhitespaceMode.Preformatted))
                throw new System.ArgumentOutOfRangeException(nameof(value));
            _textWhitespaceMode = value;
        }
    }
    private PdfTextWhitespaceMode? _textWhitespaceMode;

    /// <summary>Expandable boundaries when the paragraph uses <see cref="OfficeAlignment.Justify"/>. The default expands word separators.</summary>
    public PdfJustificationMode JustificationMode {
        get => _justificationMode;
        set {
            if (value < PdfJustificationMode.Words || value > PdfJustificationMode.Characters)
                throw new System.ArgumentOutOfRangeException(nameof(value));
            _justificationMode = value;
        }
    }
    private PdfJustificationMode _justificationMode;

    /// <summary>When true, a justified paragraph also expands lines ending with an explicit line break. The default retains natural spacing on those lines.</summary>
    public bool JustifyExplicitLineBreaks { get; set; }

    /// <summary>When true, a justified paragraph also expands its final line. The default retains natural spacing on that line.</summary>
    public bool JustifyLastLine { get; set; }
    /// <summary>Places justified lines that are not stretched, such as the last line, at the right edge, as right-to-left text does.</summary>
    internal bool AlignJustifiedRemainderRight { get; set; }

    /// <summary>Places the start indent and the first-line indent at the right, as right-to-left text does.</summary>
    internal bool IndentsFromRight { get; set; }

    /// <summary>Uses the imported Word ordinary-space resource when admitting justified lines.</summary>
    internal bool UseWordJustificationSpacing { get; set; }

    /// <summary>
    /// Lets lines with Word's word spacing admit a word by compressing their spaces. Word 2013 and later layout does
    /// this for justified lines; earlier layout modes only ever stretch their spaces.
    /// </summary>
    internal bool CompressJustifiedWordSpaces { get; set; } = true;

    /// <summary>The justification mode line breaking compresses spaces with, or null when it keeps natural spaces.</summary>
    internal PdfJustificationMode? WordCompressionMode(OfficeAlignment alignment) =>
        WordCompressionMode(UseWordJustificationSpacing && CompressJustifiedWordSpaces, JustificationMode, alignment);

    /// <summary>
    /// A justified line weighs compressing its spaces against stretching them. A line of another alignment never
    /// stretches, so it takes every word that fits, as character justification does.
    /// </summary>
    internal static PdfJustificationMode? WordCompressionMode(bool compress, PdfJustificationMode mode, OfficeAlignment alignment) =>
        !compress ? null : alignment == OfficeAlignment.Justify ? mode : PdfJustificationMode.Characters;

    /// <summary>When true, the paragraph starts on a new page instead of splitting across pages.</summary>
    public bool KeepTogether { get; set; }
    /// <summary>Imported document policy when kept or minimum orphan lines exceed a complete continuation frame.</summary>
    internal PdfKeepTogetherOverflowBehavior KeepTogetherOverflow { get; set; }
    /// <summary>Imported document policy allowing one body line at an empty page to overlap an expanded running footer, within the original body margins.</summary>
    internal bool AllowFirstLineOverlapWithRunningFooter { get; set; }
    /// <summary>Imported document policy narrowing indents that leave no text width in a frame, as Word keeps laying out the text.</summary>
    internal bool FitIndentsToFrame { get; set; }
    /// <summary>When true, the paragraph moves to the next page when it would otherwise be separated from the following paragraph.</summary>
    public bool KeepWithNext { get; set; }
    /// <summary>Imported document policy for a group of kept paragraphs that does not fit in its frame.</summary>
    internal PdfKeepWithNextSplit KeepWithNextSplit { get; set; }
    /// <summary>When true, paragraph page splits avoid single-line widows and orphans where the page frame allows it.</summary>
    public bool WidowControl { get; set; }
    /// <summary>
    /// Minimum number of paragraph lines kept at the bottom of a page when the paragraph splits.
    /// Zero uses the two-line default when <see cref="WidowControl"/> is enabled, or disables this constraint otherwise.
    /// </summary>
    public int MinimumOrphanLines {
        get => _minimumOrphanLines;
        set {
            ValidateNonNegativeValue(value, nameof(MinimumOrphanLines), "Paragraph minimum orphan line count cannot be negative.");
            _minimumOrphanLines = value;
        }
    }
    /// <summary>
    /// Minimum number of paragraph lines carried to the top of the following page when the paragraph splits.
    /// Zero uses the two-line default when <see cref="WidowControl"/> is enabled, or disables this constraint otherwise.
    /// </summary>
    public int MinimumWidowLines {
        get => _minimumWidowLines;
        set {
            ValidateNonNegativeValue(value, nameof(MinimumWidowLines), "Paragraph minimum widow line count cannot be negative.");
            _minimumWidowLines = value;
        }
    }

    /// <summary>Creates a copy of this paragraph style.</summary>
    public PdfParagraphStyle Clone() {
        var clone = new PdfParagraphStyle {
            AnchoredCanvas = AnchoredCanvas,
            CellFrame = CellFrame,
            FitsCellWidth = FitsCellWidth,
            TextWhitespaceMode = TextWhitespaceMode,
            JustificationMode = JustificationMode,
            JustifyExplicitLineBreaks = JustifyExplicitLineBreaks,
            JustifyLastLine = JustifyLastLine,
            AlignJustifiedRemainderRight = AlignJustifiedRemainderRight,
            IndentsFromRight = IndentsFromRight,
            UseWordJustificationSpacing = UseWordJustificationSpacing,
            CompressJustifiedWordSpaces = CompressJustifiedWordSpaces,
            FontSize = FontSize,
            _spacing = _spacing,
            LineHeight = LineHeight,
            IndentStart = IndentStart,
            IndentEnd = IndentEnd,
            FirstLineIndent = FirstLineIndent,
            SpacingBefore = SpacingBefore,
            SpacingAfter = SpacingAfter,
            DefaultTabStopWidth = DefaultTabStopWidth,
            KeepTogether = KeepTogether,
            KeepTogetherOverflow = KeepTogetherOverflow,
            AllowFirstLineOverlapWithRunningFooter = AllowFirstLineOverlapWithRunningFooter,
            FitIndentsToFrame = FitIndentsToFrame,
            KeepWithNext = KeepWithNext,
            KeepWithNextSplit = KeepWithNextSplit,
            SuppressLineNumbers = SuppressLineNumbers,
            WidowControl = WidowControl,
            MinimumOrphanLines = MinimumOrphanLines,
            MinimumWidowLines = MinimumWidowLines
        };

        foreach (PdfTabStop tabStop in _tabStops) {
            clone._tabStops.Add(tabStop.Clone());
        }

        return clone;
    }

    /// <summary>Whether the lines are left out of the line numbers beside the text.</summary>
    internal bool SuppressLineNumbers { get; set; }

    /// <summary>Adds an explicit paragraph tab stop.</summary>
    /// <param name="position">Physical tab stop position relative to the paragraph text frame.</param>
    /// <param name="alignment">Text alignment anchored at this tab stop.</param>
    /// <param name="leader">Leader fill rendered before the following text.</param>
    public PdfTabStop AddTabStop(global::OfficeIMO.OfficeLength position, PdfTabAlignment alignment = PdfTabAlignment.Left, PdfTabLeaderStyle leader = PdfTabLeaderStyle.None) {
        PdfTabStop tabStop = new PdfTabStop(position, alignment, leader);
        _tabStops.Add(tabStop);
        return tabStop;
    }

    internal PdfTabStop AddTabStop(PdfTabStop tabStop) {
        Guard.NotNull(tabStop, nameof(tabStop));
        _tabStops.Add(tabStop);
        return tabStop;
    }

    /// <summary>Removes an explicit paragraph tab stop.</summary>
    /// <param name="tabStop">Tab stop to remove.</param>
    /// <returns>True when the tab stop was removed.</returns>
    public bool RemoveTabStop(PdfTabStop tabStop) => _tabStops.Remove(tabStop);

    /// <summary>Removes all explicit paragraph tab stops.</summary>
    public void ClearTabStops() {
        _tabStops.Clear();
    }

    private static void ValidateNonNegativeFiniteValue(double value, string paramName, string message) {
        if (value < 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }

    private static void ValidateNonNegativeValue(int value, string paramName, string message) {
        if (value < 0) {
            throw new System.ArgumentOutOfRangeException(paramName, value, message);
        }
    }

    private static void ValidateOptionalNonNegativeFiniteValue(double? value, string paramName, string message) {
        if (value.HasValue) {
            ValidateNonNegativeFiniteValue(value.Value, paramName, message);
        }
    }

    private static void ValidateOptionalPositiveFiniteValue(double? value, string paramName, string message) {
        if (value.HasValue && (value.Value <= 0 || double.IsNaN(value.Value) || double.IsInfinity(value.Value))) {
            throw new System.ArgumentException(message, paramName);
        }
    }
}
