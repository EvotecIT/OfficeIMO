namespace OfficeIMO.Pdf;

/// <summary>
/// Reusable heading style for levels 1 through 9, including typography and vertical rhythm.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfHeadingStyle {
    private global::OfficeIMO.OfficeLength? _fontSize;
    private double? _lineHeight;
    private global::OfficeIMO.OfficeLength? _spacingBefore;
    private global::OfficeIMO.OfficeLength? _spacingAfter;
    private string? _fontFamily;
    private readonly System.Collections.Generic.List<PdfTabStop> _tabStops = new();

    private PdfStyleLineSpacing _spacing;

    /// <summary>Line spacing. When null the writer uses the built-in heading line height.</summary>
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

    /// <summary>Heading font size in points. When null the writer uses the built-in size for the heading level.</summary>
    public global::OfficeIMO.OfficeLength? FontSize {
        get => _fontSize;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(FontSize), "Heading font size must be a positive finite value.");
            _fontSize = value;
        }
    }

    /// <summary>Imported line advance multiplier relative to the heading font size, used when <see cref="LineSpacing"/> is null.</summary>
    internal double? LineHeight {
        get => _lineHeight;
        set {
            ValidateOptionalPositiveFiniteValue(value, nameof(LineHeight), "Heading line height must be a positive finite value.");
            _lineHeight = value;
        }
    }

    /// <summary>Vertical space before the heading. When null the writer adds no space before.</summary>
    public global::OfficeIMO.OfficeLength? SpacingBefore {
        get => _spacingBefore;
        set {
            ValidateOptionalNonNegativeFiniteValue(value?.ToPoints(), nameof(SpacingBefore), "Heading spacing before must be a non-negative finite value.");
            _spacingBefore = value;
        }
    }

    /// <summary>Vertical space after the heading, in points. When null the writer uses the built-in heading spacing.</summary>
    public global::OfficeIMO.OfficeLength? SpacingAfter {
        get => _spacingAfter;
        set {
            ValidateOptionalNonNegativeFiniteValue(value?.ToPoints(), nameof(SpacingAfter), "Heading spacing after must be a non-negative finite value.");
            _spacingAfter = value;
        }
    }

    /// <summary>Heading text color. A heading block color overrides this value.</summary>
    public global::OfficeIMO.OfficeColor? Color { get; set; }

    /// <summary>Heading font slot. When null the writer uses the document default font family.</summary>
    public PdfStandardFont? Font { get; set; }

    /// <summary>Optional registered embedded family used by heading text. <see cref="Font"/> remains its fallback.</summary>
    public string? FontFamily {
        get => _fontFamily;
        set {
            if (value != null) {
                Guard.NotNullOrWhiteSpace(value, nameof(FontFamily));
            }

            _fontFamily = value?.Trim();
        }
    }

    /// <summary>Explicit text stops and bar rules relative to the heading text frame.</summary>
    public System.Collections.Generic.IReadOnlyList<PdfTabStop> TabStops => _tabStops;

    /// <summary>Adds a text stop or stationary bar rule at the specified finite position.</summary>
    public PdfTabStop AddTabStop(global::OfficeIMO.OfficeLength position, PdfTabAlignment alignment = PdfTabAlignment.Left, PdfTabLeaderStyle leader = PdfTabLeaderStyle.None) {
        var stop = new PdfTabStop(position, alignment, leader);
        _tabStops.Add(stop);
        return stop;
    }

    /// <summary>Removes an explicit heading text stop or bar rule.</summary>
    /// <param name="tabStop">Tab stop to remove.</param>
    /// <returns>True when the tab stop was removed.</returns>
    public bool RemoveTabStop(PdfTabStop tabStop) => _tabStops.Remove(tabStop);

    internal PdfTabStop AddTabStop(PdfTabStop tabStop) {
        Guard.NotNull(tabStop, nameof(tabStop));
        _tabStops.Add(tabStop);
        return tabStop;
    }

    /// <summary>Removes all explicit heading text stops and bar rules.</summary>
    public void ClearTabStops() => _tabStops.Clear();

    /// <summary>When true, headings use the bold variant of the document font.</summary>
    public bool Bold { get; set; } = true;

    /// <summary>When true, <see cref="SpacingBefore"/> is honored even when the heading starts a page or column.</summary>
    public bool ApplySpacingBeforeAtTop { get; set; }

    /// <summary>When true, the heading moves to the next page when it would otherwise be separated from the following paragraph.</summary>
    public bool KeepWithNext { get; set; } = true;

    /// <summary>The imported paragraph's rules for splitting between pages; a heading without them moves to the next page whole.</summary>
    internal PdfParagraphStyle? LinePagination { get; set; }

    /// <summary>Imported paragraph left indent, in points, applied to the heading text frame.</summary>
    internal double LeftIndent { get; set; }

    /// <summary>How far the lines after the first start to the right of it, in points.</summary>
    internal double HangingIndent { get; set; }

    /// <summary>Imported paragraph right indent, in points, applied to the heading text frame.</summary>
    internal double RightIndent { get; set; }

    /// <summary>Retains the imported paragraph's native justified-line admission policy.</summary>
    internal bool UseWordJustificationSpacing { get; set; }

    /// <summary>Retains the imported heading's expandable boundary mode.</summary>
    internal PdfJustificationMode JustificationMode { get; set; }

    /// <summary>Retains whether imported source expands an explicit-break line.</summary>
    internal bool JustifyExplicitLineBreaks { get; set; }

    /// <summary>Retains whether imported source expands its final logical line.</summary>
    internal bool JustifyLastLine { get; set; }
    internal bool AlignJustifiedRemainderRight { get; set; }
    internal bool CompressJustifiedWordSpaces { get; set; } = true;
    /// <summary>The distance between a source's automatic tab stops, in points, when it differs from the PDF default.</summary>
    internal double? DefaultTabStopWidth { get; set; }

    /// <summary>Creates a copy of this heading style.</summary>
    public PdfHeadingStyle Clone() {
        var clone = new PdfHeadingStyle {
            AnchoredCanvas = AnchoredCanvas,
            OutlinedByPageMark = OutlinedByPageMark,
            SuppressLineNumbers = SuppressLineNumbers,
            UseWordJustificationSpacing = UseWordJustificationSpacing,
            LeftIndent = LeftIndent,
            HangingIndent = HangingIndent,
            RightIndent = RightIndent,
            JustificationMode = JustificationMode,
            JustifyExplicitLineBreaks = JustifyExplicitLineBreaks,
            JustifyLastLine = JustifyLastLine,
            AlignJustifiedRemainderRight = AlignJustifiedRemainderRight,
            CompressJustifiedWordSpaces = CompressJustifiedWordSpaces,
            DefaultTabStopWidth = DefaultTabStopWidth,
            FontSize = FontSize,
            _spacing = _spacing,
            LineHeight = LineHeight,
            SpacingBefore = SpacingBefore,
            SpacingAfter = SpacingAfter,
            Color = Color,
            Font = Font,
            FontFamily = FontFamily,
            Bold = Bold,
            ApplySpacingBeforeAtTop = ApplySpacingBeforeAtTop,
            KeepWithNext = KeepWithNext,
            LinePagination = LinePagination
        };
        foreach (PdfTabStop stop in _tabStops) clone._tabStops.Add(stop.Clone());
        return clone;
    }

    /// <summary>Whether the lines are left out of the line numbers beside the text.</summary>
    internal bool SuppressLineNumbers { get; set; }

    /// <summary>Whether <see cref="PdfCreateOptions.PageMarkNavigation"/> holds the outline entry of the heading.</summary>
    internal bool OutlinedByPageMark { get; set; }

    /// <summary>Absolute page content bound to the heading after pagination.</summary>
    internal PdfCanvasBlock? AnchoredCanvas { get; set; }

    internal double GetFontSize(int level) {
        return (FontSize?.ToPoints()) ?? GetDefaultFontSize(level);
    }

    internal double GetLeading(double fontSize) {
        return LayoutLineSpacing?.GetAdvance(fontSize) ?? fontSize * (LineHeight ?? 1.25D);
    }

    internal double GetSpacingAfter(double leading) {
        return (SpacingAfter?.ToPoints()) ?? leading * 0.25D;
    }

    internal static double GetDefaultFontSize(int level) {
        return level switch { 1 => 24D, 2 => 18D, 3 => 14D, _ => 12D };
    }

    private static void ValidateNonNegativeFiniteValue(double value, string paramName, string message) {
        if (value < 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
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
