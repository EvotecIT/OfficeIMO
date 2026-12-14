namespace OfficeIMO.IWork;

/// <summary>Horizontal alignment recovered from an iWork paragraph style.</summary>
public enum IWorkTextAlignment {
    /// <summary>Alignment follows the source language and writing direction.</summary>
    Natural,
    /// <summary>Align text to the left edge.</summary>
    Left,
    /// <summary>Center text between both edges.</summary>
    Center,
    /// <summary>Align text to the right edge.</summary>
    Right,
    /// <summary>Expand text to both edges.</summary>
    Justified
}

/// <summary>The source delimiter that ended an iWork text paragraph.</summary>
public enum IWorkParagraphBreakKind {
    /// <summary>No terminal paragraph delimiter was recovered.</summary>
    None,
    /// <summary>A normal paragraph delimiter.</summary>
    Paragraph,
    /// <summary>A section boundary.</summary>
    Section,
    /// <summary>A layout boundary.</summary>
    Layout,
    /// <summary>An explicit page boundary.</summary>
    Page
}

/// <summary>An immutable RGB color recovered from an iWork style.</summary>
public sealed class IWorkColor {
    internal IWorkColor(byte red, byte green, byte blue, byte alpha) {
        Red = red;
        Green = green;
        Blue = blue;
        Alpha = alpha;
    }

    /// <summary>Gets the red component.</summary>
    public byte Red { get; }
    /// <summary>Gets the green component.</summary>
    public byte Green { get; }
    /// <summary>Gets the blue component.</summary>
    public byte Blue { get; }
    /// <summary>Gets the alpha component.</summary>
    public byte Alpha { get; }
    /// <summary>Gets the opaque RGB representation used by Office formats.</summary>
    public string RgbHex => $"{Red:X2}{Green:X2}{Blue:X2}";
}

/// <summary>Character formatting recovered from an iWork text style.</summary>
public sealed class IWorkTextStyle {
    internal IWorkTextStyle(string? name, bool? bold, bool? italic, bool? underline,
        bool? strikethrough, double? fontSizePoints, string? fontName,
        IWorkColor? color, IWorkColor? backgroundColor, double? characterTrackingEm = null) {
        Name = name;
        Bold = bold;
        Italic = italic;
        Underline = underline;
        Strikethrough = strikethrough;
        FontSizePoints = fontSizePoints;
        FontName = fontName;
        Color = color;
        BackgroundColor = backgroundColor;
        CharacterTrackingEm = characterTrackingEm;
    }

    /// <summary>Gets the source style name, when present.</summary>
    public string? Name { get; }
    /// <summary>Gets the explicit bold setting.</summary>
    public bool? Bold { get; }
    /// <summary>Gets the explicit italic setting.</summary>
    public bool? Italic { get; }
    /// <summary>Gets the explicit underline setting.</summary>
    public bool? Underline { get; }
    /// <summary>Gets the explicit strikethrough setting.</summary>
    public bool? Strikethrough { get; }
    internal double? FontSizePoints { get; }
    /// <summary>Gets the font size.</summary>
    public OfficeLength? FontSize => IWorkUnits.FromPoints(FontSizePoints);
    /// <summary>Gets the font family name.</summary>
    public string? FontName { get; }
    /// <summary>Gets the foreground color.</summary>
    public IWorkColor? Color { get; }
    /// <summary>Gets the background or highlight color.</summary>
    public IWorkColor? BackgroundColor { get; }
    /// <summary>Gets additional character spacing as a fraction of the effective font size. Zero explicitly clears inherited tracking.</summary>
    public double? CharacterTrackingEm { get; }
    internal double? CharacterSpacingPoints => CharacterTrackingEm is double tracking
        ? tracking == 0 ? 0 : FontSizePoints is double size ? tracking * size : null : null;
    /// <summary>Gets character spacing when tracking and its effective font size are known.</summary>
    public OfficeLength? CharacterSpacing => IWorkUnits.FromPoints(CharacterSpacingPoints);
}

/// <summary>Paragraph formatting recovered from an iWork paragraph style.</summary>
public sealed class IWorkParagraphStyle {
    internal IWorkParagraphStyle(string? name, IWorkTextAlignment? alignment,
        double? firstLineIndentPoints, double? leftIndentPoints, double? rightIndentPoints,
        double? spaceBeforePoints, double? spaceAfterPoints, bool? pageBreakBefore,
        bool? keepWithNext, bool? keepLinesTogether, IWorkTextStyle textStyle, double? lineSpacingMultiplier = null,
        IReadOnlyList<IWorkTabStop>? tabStops = null, string? decimalTabSymbol = null, bool decimalTabSymbolDeclared = false) {
        Name = name;
        Alignment = alignment;
        FirstLineIndentPoints = firstLineIndentPoints;
        LeftIndentPoints = leftIndentPoints;
        RightIndentPoints = rightIndentPoints;
        SpaceBeforePoints = spaceBeforePoints;
        SpaceAfterPoints = spaceAfterPoints;
        PageBreakBefore = pageBreakBefore;
        KeepWithNext = keepWithNext;
        KeepLinesTogether = keepLinesTogether;
        TextStyle = textStyle;
        LineSpacingMultiplier = lineSpacingMultiplier;
        TabStops = tabStops;
        DecimalTabSymbol = decimalTabSymbol;
        DecimalTabSymbolDeclared = decimalTabSymbolDeclared || decimalTabSymbol != null;
    }

    /// <summary>Gets the source style name, when present.</summary>
    public string? Name { get; }
    /// <summary>Gets paragraph alignment.</summary>
    public IWorkTextAlignment? Alignment { get; }
    internal double? FirstLineIndentPoints { get; }
    /// <summary>Gets first-line indentation.</summary>
    public OfficeLength? FirstLineIndent => IWorkUnits.FromPoints(FirstLineIndentPoints);
    internal double? LeftIndentPoints { get; }
    /// <summary>Gets left indentation.</summary>
    public OfficeLength? LeftIndent => IWorkUnits.FromPoints(LeftIndentPoints);
    internal double? RightIndentPoints { get; }
    /// <summary>Gets right indentation.</summary>
    public OfficeLength? RightIndent => IWorkUnits.FromPoints(RightIndentPoints);
    internal double? SpaceBeforePoints { get; }
    /// <summary>Gets spacing before the paragraph.</summary>
    public OfficeLength? SpaceBefore => IWorkUnits.FromPoints(SpaceBeforePoints);
    internal double? SpaceAfterPoints { get; }
    /// <summary>Gets spacing after the paragraph.</summary>
    public OfficeLength? SpaceAfter => IWorkUnits.FromPoints(SpaceAfterPoints);
    /// <summary>Gets positive relative line spacing, including the qualified single-line default of an empty source declaration; null when absent, cleared or unqualified.</summary>
    public double? LineSpacingMultiplier { get; }
    /// <summary>Gets qualified custom tabs; null means unspecified and an empty list clears inherited source tabs.</summary>
    public IReadOnlyList<IWorkTabStop>? TabStops { get; }
    /// <summary>Gets an explicit period or comma used by decimal tabs; null when unspecified, cleared or unqualified.</summary>
    public string? DecimalTabSymbol { get; }

    // An explicit native clear must suppress a cell default; absence inherits it.
    internal bool DecimalTabSymbolDeclared { get; }
    /// <summary>Gets whether the paragraph starts on a new page.</summary>
    public bool? PageBreakBefore { get; }
    /// <summary>Gets whether the paragraph should stay with the next paragraph.</summary>
    public bool? KeepWithNext { get; }
    /// <summary>Gets whether the paragraph lines should stay together.</summary>
    public bool? KeepLinesTogether { get; }
    /// <summary>Gets character defaults carried by the paragraph style.</summary>
    public IWorkTextStyle TextStyle { get; }
}

/// <summary>One contiguous rich-text run.</summary>
public sealed class IWorkTextRun {
    internal IWorkTextRun(string text, IWorkTextStyle style, string? hyperlink, IWorkInlineObject? inlineObject = null) {
        Text = text;
        Style = style;
        Hyperlink = hyperlink;
        InlineObject = inlineObject;
    }

    /// <summary>Gets run text.</summary>
    public string Text { get; }
    /// <summary>Gets resolved run formatting.</summary>
    public IWorkTextStyle Style { get; }
    /// <summary>Gets a source hyperlink target, including native Keynote slide references, when present.</summary>
    public string? Hyperlink { get; }
    /// <summary>Gets the drawable attachment at this run's source position, or null for an ordinary text run.</summary>
    public IWorkInlineObject? InlineObject { get; }
}

/// <summary>One paragraph in an iWork rich-text storage.</summary>
public sealed class IWorkTextParagraph {
    internal IWorkTextParagraph(IReadOnlyList<IWorkTextRun> runs, IWorkParagraphStyle style,
        ulong? listIdentifier, int listLevel, string? listLabel,
        IWorkParagraphBreakKind breakKind, string? listFontName = null,
        IWorkListMarkerKind listMarkerKind = IWorkListMarkerKind.Text, IWorkListLayout? listLayout = null,
        int? listNumber = null, int? listStartNumber = null) {
        Runs = Array.AsReadOnly(runs.ToArray());
        Style = style;
        ListIdentifier = listIdentifier;
        ListLevel = listLevel;
        ListLabel = listLabel;
        ListFontName = listFontName;
        ListLayout = listLayout;
        ListNumber = listNumber;
        ListStartNumber = listStartNumber;
        ListMarkerKind = listLevel < 0 ? IWorkListMarkerKind.None : listMarkerKind;
        BreakKind = breakKind;
    }

    /// <summary>Gets rich-text runs in source order.</summary>
    public IReadOnlyList<IWorkTextRun> Runs { get; }
    /// <summary>Gets resolved paragraph formatting.</summary>
    public IWorkParagraphStyle Style { get; }
    /// <summary>Gets the stable source list-style identifier, or null for a non-list paragraph.</summary>
    public ulong? ListIdentifier { get; }
    /// <summary>Gets the explicit zero-based list level, falling back to indentation when unavailable, or -1 for a non-list paragraph.</summary>
    public int ListLevel { get; }
    /// <summary>Gets the source string label or the initial marker for a recovered numbering kind.
    /// A numbering marker describes its format, not a qualified paragraph counter or restart value.</summary>
    public string? ListLabel { get; }
    /// <summary>Gets the qualified decimal counter for this paragraph, or null when its numbering is unqualified.</summary>
    public int? ListNumber { get; }
    /// <summary>Gets a qualified explicit decimal start or restart declared on this paragraph, or null for continuation or unqualified numbering.</summary>
    public int? ListStartNumber { get; }
    /// <summary>Gets the explicit marker font, including inherited list-style formatting, or null when unspecified or cleared.</summary>
    public string? ListFontName { get; }
    /// <summary>Gets selected character-marker layout, or null when unspecified or unqualified.</summary>
    public IWorkListLayout? ListLayout { get; }
    /// <summary>Gets the native marker kind; literal text labels are never inferred to be numbering.</summary>
    public IWorkListMarkerKind ListMarkerKind { get; }
    /// <summary>Gets the delimiter that ended the paragraph.</summary>
    public IWorkParagraphBreakKind BreakKind { get; }
    /// <summary>Gets paragraph text without its terminal delimiter.</summary>
    public string Text => string.Concat(Runs.Select(run => run.Text));
}

/// <summary>Immutable rich text recovered from one iWork text storage.</summary>
public sealed class IWorkTextContent {
    private string? _plainText;

    internal IWorkTextContent(IReadOnlyList<IWorkTextParagraph> paragraphs,
        bool isComplete, bool isTextComplete, bool hasInvalidSourceText = false,
        bool hasUnresolvedInlineObjects = false, bool? isFormattingComplete = null,
        IWorkObjectIdentity? sourceIdentity = null) {
        Paragraphs = Array.AsReadOnly(paragraphs.ToArray());
        IsComplete = isComplete;
        IsTextComplete = isTextComplete;
        HasInvalidSourceText = hasInvalidSourceText;
        HasUnresolvedInlineObjects = hasUnresolvedInlineObjects;
        IsFormattingComplete = isFormattingComplete ?? isComplete;
        SourceIdentity = sourceIdentity;
    }

    /// <summary>Gets paragraphs, including meaningful empty paragraphs.</summary>
    public IReadOnlyList<IWorkTextParagraph> Paragraphs { get; }
    /// <summary>Gets the native text-storage identity when the content was read from a source record.</summary>
    public IWorkObjectIdentity? SourceIdentity { get; }
    /// <summary>Gets whether text and all referenced style records were decoded.</summary>
    public bool IsComplete { get; }
    /// <summary>Gets whether all source text was decoded independently of its formatting.</summary>
    public bool IsTextComplete { get; }
    /// <summary>Gets whether source text contains invalid encoding, unsupported characters, or malformed text fields.</summary>
    public bool HasInvalidSourceText { get; }
    /// <summary>Gets whether inline object markers could not be resolved into editable content.</summary>
    public bool HasUnresolvedInlineObjects { get; }
    /// <summary>Gets whether the referenced paragraph, list, run, and hyperlink formatting was decoded.</summary>
    public bool IsFormattingComplete { get; }
    /// <summary>Gets normalized plain text while preserving paragraph boundaries.</summary>
    public string PlainText => _plainText ??= string.Join("\n", Paragraphs.Select(paragraph => paragraph.Text));
}

/// <summary>Headers and footers associated with one Pages section in source order.</summary>
public sealed class IWorkPagesSection {
    internal IWorkPagesSection(int index,
        IReadOnlyList<IWorkPagesRunningText>? firstPageHeaders,
        IReadOnlyList<IWorkPagesRunningText>? firstPageFooters,
        IReadOnlyList<IWorkPagesRunningText>? evenPageHeaders,
        IReadOnlyList<IWorkPagesRunningText>? evenPageFooters,
        IReadOnlyList<IWorkPagesRunningText>? defaultPageHeaders,
        IReadOnlyList<IWorkPagesRunningText>? defaultPageFooters,
        bool differentFirstPage = false, bool differentOddAndEvenPages = false,
        bool hideFirstPageHeadersAndFooters = false,
        bool inheritsPreviousPageText = false) {
        Index = index;
        DifferentFirstPage = differentFirstPage;
        DifferentOddAndEvenPages = differentOddAndEvenPages;
        HideFirstPageHeadersAndFooters = hideFirstPageHeadersAndFooters;
        InheritsPreviousPageText = inheritsPreviousPageText;
        HasFirstPageTemplate = firstPageHeaders != null || firstPageFooters != null;
        HasEvenPageTemplate = evenPageHeaders != null || evenPageFooters != null;
        HasDefaultPageTemplate = defaultPageHeaders != null || defaultPageFooters != null;
        FirstPageHeaders = Freeze(firstPageHeaders);
        FirstPageFooters = Freeze(firstPageFooters);
        EvenPageHeaders = Freeze(evenPageHeaders);
        EvenPageFooters = Freeze(evenPageFooters);
        DefaultPageHeaders = Freeze(defaultPageHeaders);
        DefaultPageFooters = Freeze(defaultPageFooters);
        FirstPageHeaderContents = ContentOf(FirstPageHeaders);
        FirstPageFooterContents = ContentOf(FirstPageFooters);
        EvenPageHeaderContents = ContentOf(EvenPageHeaders);
        EvenPageFooterContents = ContentOf(EvenPageFooters);
        DefaultPageHeaderContents = ContentOf(DefaultPageHeaders);
        DefaultPageFooterContents = ContentOf(DefaultPageFooters);
        SelectedHeaderContents = SelectContents(FirstPageHeaderContents, EvenPageHeaderContents, DefaultPageHeaderContents);
        SelectedFooterContents = SelectContents(FirstPageFooterContents, EvenPageFooterContents, DefaultPageFooterContents);
        HeaderContents = Array.AsReadOnly(FirstPageHeaderContents
            .Concat(EvenPageHeaderContents).Concat(DefaultPageHeaderContents).ToArray());
        FooterContents = Array.AsReadOnly(FirstPageFooterContents
            .Concat(EvenPageFooterContents).Concat(DefaultPageFooterContents).ToArray());
    }

    /// <summary>Gets the zero-based source section index.</summary>
    public int Index { get; }
    /// <summary>Gets whether the section selects its first-page template instead of the default template.</summary>
    public bool DifferentFirstPage { get; }
    /// <summary>Gets whether the section selects its even-page template on even pages.</summary>
    public bool DifferentOddAndEvenPages { get; }
    /// <summary>Gets whether headers and footers are hidden on the section's first page.</summary>
    public bool HideFirstPageHeadersAndFooters { get; }
    internal bool InheritsPreviousPageText { get; }
    internal IReadOnlyList<IWorkPagesRunningText> FirstPageHeaders { get; }
    internal IReadOnlyList<IWorkPagesRunningText> FirstPageFooters { get; }
    internal IReadOnlyList<IWorkPagesRunningText> EvenPageHeaders { get; }
    internal IReadOnlyList<IWorkPagesRunningText> EvenPageFooters { get; }
    internal IReadOnlyList<IWorkPagesRunningText> DefaultPageHeaders { get; }
    internal IReadOnlyList<IWorkPagesRunningText> DefaultPageFooters { get; }
    /// <summary>Gets whether the source declares a distinct first-page template.</summary>
    public bool HasFirstPageTemplate { get; }
    /// <summary>Gets whether the source declares a distinct even-page template.</summary>
    public bool HasEvenPageTemplate { get; }
    /// <summary>Gets whether the source declares a default odd-page template.</summary>
    public bool HasDefaultPageTemplate { get; }
    /// <summary>Gets rich first-page header storages.</summary>
    public IReadOnlyList<IWorkTextContent> FirstPageHeaderContents { get; }
    /// <summary>Gets rich first-page footer storages.</summary>
    public IReadOnlyList<IWorkTextContent> FirstPageFooterContents { get; }
    /// <summary>Gets rich even-page header storages.</summary>
    public IReadOnlyList<IWorkTextContent> EvenPageHeaderContents { get; }
    /// <summary>Gets rich even-page footer storages.</summary>
    public IReadOnlyList<IWorkTextContent> EvenPageFooterContents { get; }
    /// <summary>Gets rich default odd-page header storages.</summary>
    public IReadOnlyList<IWorkTextContent> DefaultPageHeaderContents { get; }
    /// <summary>Gets rich default odd-page footer storages.</summary>
    public IReadOnlyList<IWorkTextContent> DefaultPageFooterContents { get; }
    /// <summary>Gets header storages selected by section settings, in first/even/default template order. This is a semantic inventory, not a rendered page count.</summary>
    public IReadOnlyList<IWorkTextContent> SelectedHeaderContents { get; }
    /// <summary>Gets footer storages selected by section settings, in first/even/default template order. This is a semantic inventory, not a rendered page count.</summary>
    public IReadOnlyList<IWorkTextContent> SelectedFooterContents { get; }
    /// <summary>Gets all rich header storages in first/even/default source-template order.</summary>
    public IReadOnlyList<IWorkTextContent> HeaderContents { get; }
    /// <summary>Gets all rich footer storages in first/even/default source-template order.</summary>
    public IReadOnlyList<IWorkTextContent> FooterContents { get; }

    private IReadOnlyList<IWorkTextContent> SelectContents(IReadOnlyList<IWorkTextContent> first,
        IReadOnlyList<IWorkTextContent> even, IReadOnlyList<IWorkTextContent> defaults) =>
        Array.AsReadOnly((DifferentFirstPage && !HideFirstPageHeadersAndFooters ? first : Array.Empty<IWorkTextContent>())
            .Concat(DifferentOddAndEvenPages ? even : Array.Empty<IWorkTextContent>())
            .Concat(defaults).ToArray());

    private static IReadOnlyList<IWorkPagesRunningText> Freeze(IReadOnlyList<IWorkPagesRunningText>? stories) =>
        stories is { Count: > 0 } ? Array.AsReadOnly(stories.ToArray()) : Array.Empty<IWorkPagesRunningText>();

    private static IReadOnlyList<IWorkTextContent> ContentOf(IReadOnlyList<IWorkPagesRunningText> stories) =>
        Array.AsReadOnly(stories.Select(story => story.Content).ToArray());
}

internal readonly record struct IWorkPagesRunningText(IWorkTextContent Content, int Position);
