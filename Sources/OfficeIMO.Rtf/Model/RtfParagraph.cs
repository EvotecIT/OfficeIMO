namespace OfficeIMO.Rtf;

/// <summary>
/// Paragraph in an RTF document.
/// </summary>
public sealed partial class RtfParagraph : IRtfBlock, IRtfColorElement {
    private List<RtfRun> _runs = new List<RtfRun>();
    private List<IRtfInline> _inlines = new List<IRtfInline>();
    private List<RtfTabStop> _tabStops = new List<RtfTabStop>();

    /// <summary>Paragraph runs.</summary>
    public IReadOnlyList<RtfRun> Runs => _runs.AsReadOnly();

    /// <summary>Paragraph inline content in original order, including non-text markers such as bookmarks.</summary>
    public IReadOnlyList<IRtfInline> Inlines => _inlines.AsReadOnly();

    /// <summary>Paragraph tab stops in RTF declaration order.</summary>
    public IReadOnlyList<RtfTabStop> TabStops => _tabStops.AsReadOnly();

    /// <summary>Paragraph alignment.</summary>
    public OfficeAlignment Alignment { get => DirectAlignment ?? OfficeAlignment.Left; set => DirectAlignment = value; }

    /// <summary>Authored Alignment override. Null inherits from the selected style; an explicit default clears that style value.</summary>
    public OfficeAlignment? DirectAlignment { get; set; }

    /// <summary>Explicit paragraph text direction represented by <c>\ltrpar</c> or <c>\rtlpar</c>.</summary>
    public RtfTextDirection? Direction { get; set; }

    /// <summary>Optional paragraph stylesheet id.</summary>
    public int? StyleId { get; set; }

    /// <summary>
    /// Keeps the parsed stream's line-spacing and active-tab state authoritative.
    /// Missing stream controls use RTF defaults in effective views; API-authored
    /// paragraphs instead inherit these properties from their selected styles.
    /// </summary>
    internal bool UseParsedParagraphDefaults { get; set; }

    /// <summary>Whether the paragraph drops its style's tab stops although it has none of its own.</summary>
    internal bool ClearStyleTabStops { get; set; }

    /// <summary>Optional list id for paragraphs bound to an RTF list override.</summary>
    public int? ListId { get; set; }

    /// <summary>Optional list definition id resolved through the list override table.</summary>
    public int? ListDefinitionId { get; set; }

    /// <summary>Optional zero-based list level.</summary>
    public int? ListLevel { get; set; }

    /// <summary>Basic list marker kind.</summary>
    public RtfListKind ListKind { get; set; } = RtfListKind.None;

    /// <summary>Marks adapter-created continuation paragraphs that belong to the preceding Markdown list item.</summary>
    internal bool MarkdownListContinuation { get; set; }

    /// <summary>Word 6/95 legacy paragraph numbering metadata from <c>\pn*</c> controls.</summary>
    [PowerForge.Fluent.NoFluent]
    public RtfLegacyNumbering LegacyNumbering { get; private set; } = new RtfLegacyNumbering();

    /// <summary>Word list marker fallback text represented by a paragraph-level <c>\listtext</c> destination.</summary>
    [PowerForge.Fluent.NoFluent]
    public RtfParagraph? ListText { get; private set; }

    /// <summary>Start (left) indentation.</summary>
    public OfficeLength? IndentStart { get; set; }

    /// <summary>End (right) indentation.</summary>
    public OfficeLength? IndentEnd { get; set; }

    /// <summary>First-line indentation.</summary>
    public OfficeLength? FirstLineIndent { get; set; }

    /// <summary>Space before paragraph.</summary>
    public OfficeLength? SpacingBefore { get; set; }

    /// <summary>Space after paragraph.</summary>
    public OfficeLength? SpacingAfter { get; set; }

    /// <summary>Whether space before the paragraph is automatically determined by the renderer.</summary>
    public bool? SpacingBeforeAuto { get; set; }

    /// <summary>Whether space after the paragraph is automatically determined by the renderer.</summary>
    public bool? SpacingAfterAuto { get; set; }

    /// <summary>Line spacing: automatic, a line multiple, or a minimum or exact line height. Null means not specified.</summary>
    public RtfLineSpacing? LineSpacing {
        get => RtfLineSpacing.FromNative(LineSpacingTwips, LineSpacingMultiple);
        set => (LineSpacingTwips, LineSpacingMultiple) = RtfLineSpacing.ToNative(value);
    }

    // The \sl value as written: twips, negative for an exact height, or 240ths of a line with \slmult1.
    internal int? LineSpacingTwips { get; set; }

    internal bool? LineSpacingMultiple { get; set; }

    private int? _backgroundColorIndex;
    private OfficeColor? _backgroundColor;

    /// <summary>Background shading colour, or <see langword="null"/> for none or inherited.</summary>
    public OfficeColor? BackgroundColor {
        get => RtfColorSlot.Get(ColorOwner, _backgroundColorIndex, _backgroundColor);
        set { _backgroundColor = value; _backgroundColorIndex = null; }
    }

    // The one-based colour table index written to RTF; setting it replaces a colour set through BackgroundColor.
    internal int? BackgroundColorIndex { get => _backgroundColorIndex; set { _backgroundColorIndex = value; _backgroundColor = null; } }

    private int? _shadingForegroundColorIndex;
    private OfficeColor? _shadingForegroundColor;

    /// <summary>Pattern shading foreground colour, or <see langword="null"/> for none or inherited.</summary>
    public OfficeColor? ShadingForegroundColor {
        get => RtfColorSlot.Get(ColorOwner, _shadingForegroundColorIndex, _shadingForegroundColor);
        set { _shadingForegroundColor = value; _shadingForegroundColorIndex = null; }
    }

    // The one-based colour table index written to RTF; setting it replaces a colour set through ShadingForegroundColor.
    internal int? ShadingForegroundColorIndex { get => _shadingForegroundColorIndex; set { _shadingForegroundColorIndex = value; _shadingForegroundColor = null; } }

    /// <summary>Raw RTF <c>\shading</c> value, where 10000 represents 100 percent.</summary>
    public int? ShadingPatternPercent { get; set; }

    /// <summary>Named RTF shading pattern.</summary>
    public RtfShadingPattern ShadingPattern { get; set; } = RtfShadingPattern.None;

    /// <summary>Top paragraph border.</summary>
    public RtfParagraphBorder TopBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Left paragraph border.</summary>
    public RtfParagraphBorder LeftBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Bottom paragraph border.</summary>
    public RtfParagraphBorder BottomBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Right paragraph border.</summary>
    public RtfParagraphBorder RightBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Border between adjacent paragraphs that have the same borders and indents.</summary>
    public RtfParagraphBorder BetweenBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Whether a page break should be emitted before this paragraph.</summary>
    public bool PageBreakBefore { get => DirectPageBreakBefore ?? false; set => DirectPageBreakBefore = value; }

    /// <summary>Authored PageBreakBefore override. Null inherits from the selected style; an explicit default clears that style value.</summary>
    public bool? DirectPageBreakBefore { get; set; }

    /// <summary>Whether this paragraph should stay on the same page as the following paragraph.</summary>
    public bool KeepWithNext { get => DirectKeepWithNext ?? false; set => DirectKeepWithNext = value; }

    /// <summary>Authored KeepWithNext override. Null inherits from the selected style; an explicit default clears that style value.</summary>
    public bool? DirectKeepWithNext { get; set; }

    /// <summary>Whether all lines in this paragraph should stay together on the same page.</summary>
    public bool KeepLinesTogether { get => DirectKeepLinesTogether ?? false; set => DirectKeepLinesTogether = value; }

    /// <summary>Authored KeepLinesTogether override. Null inherits from the selected style; an explicit default clears that style value.</summary>
    public bool? DirectKeepLinesTogether { get; set; }

    /// <summary>Whether line numbering is suppressed for this paragraph.</summary>
    public bool SuppressLineNumbers { get => DirectSuppressLineNumbers ?? false; set => DirectSuppressLineNumbers = value; }

    /// <summary>Authored SuppressLineNumbers override. Null inherits from the selected style; an explicit default clears that style value.</summary>
    public bool? DirectSuppressLineNumbers { get; set; }

    /// <summary>Paragraph-level automatic hyphenation override represented by <c>\hyphpar</c>.</summary>
    public bool? AutoHyphenation { get; set; }

    /// <summary>Whether contextual paragraph spacing is explicitly enabled or disabled.</summary>
    public bool? ContextualSpacing { get; set; }

    /// <summary>Whether the right indent is automatically adjusted when a document grid is defined.</summary>
    public bool? AdjustRightIndent { get; set; }

    /// <summary>Whether paragraph lines snap to the document line grid.</summary>
    public bool? SnapToLineGrid { get; set; }

    /// <summary>Explicit paragraph widow/orphan control. Null means not specified.</summary>
    public bool? WidowControl { get; set; }

    /// <summary>Optional paragraph outline level.</summary>
    public int? OutlineLevel { get; set; }

    /// <summary>Paragraph revision save identifier represented by <c>\pararsid</c>.</summary>
    public int? RevisionSaveId { get; set; }

    /// <summary>Absolute positioning, text wrapping, and drop-cap metadata for this paragraph.</summary>
    [PowerForge.Fluent.NoFluent]
    public RtfParagraphFrame Frame { get; private set; } = new RtfParagraphFrame();

    /// <summary>Adds a text run.</summary>
    public RtfRun AddText(string text) {
        var run = new RtfRun(text);
        _runs.Add(run);
        _inlines.Add(run);
        return run;
    }

    /// <summary>Adds a bookmark start marker at the current paragraph position.</summary>
    public RtfBookmarkMarker AddBookmarkStart(string name) {
        return AddBookmarkMarker(RtfBookmarkMarkerKind.Start, name);
    }

    /// <summary>Adds a bookmark end marker at the current paragraph position.</summary>
    public RtfBookmarkMarker AddBookmarkEnd(string name) {
        return AddBookmarkMarker(RtfBookmarkMarkerKind.End, name);
    }

    /// <summary>Adds an RTF field at the current paragraph position.</summary>
    public RtfField AddField(string instruction) {
        var field = new RtfField(instruction);
        AddField(field);
        return field;
    }

    /// <summary>Adds a Word <c>EQ</c> equation field with cached visible fallback text.</summary>
    public RtfField AddEquationField(string equationInstruction, string resultText) {
        ArgumentNullException.ThrowIfNull(equationInstruction);
        string trimmed = equationInstruction.Trim();
        bool hasEqPrefix = trimmed.StartsWith("EQ", StringComparison.OrdinalIgnoreCase)
            && (trimmed.Length == 2 || char.IsWhiteSpace(trimmed[2]));
        RtfField field = AddField(hasEqPrefix ? trimmed : "EQ " + trimmed);
        field.AddText(resultText ?? string.Empty);
        return field;
    }

    /// <summary>Adds a generated text marker at the current paragraph position.</summary>
    public RtfGeneratedText AddGeneratedText(RtfGeneratedTextKind kind, string? fallbackText = null) {
        var generatedText = new RtfGeneratedText(kind, fallbackText);
        AddGeneratedText(generatedText);
        return generatedText;
    }

    /// <summary>Adds a generated current page number marker.</summary>
    public RtfGeneratedText AddPageNumber(string? fallbackText = null) {
        return AddGeneratedText(RtfGeneratedTextKind.PageNumber, fallbackText);
    }

    /// <summary>Adds a generated current section number marker.</summary>
    public RtfGeneratedText AddSectionNumber(string? fallbackText = null) {
        return AddGeneratedText(RtfGeneratedTextKind.SectionNumber, fallbackText);
    }

    /// <summary>Adds a generated current date marker.</summary>
    public RtfGeneratedText AddCurrentDate(string? fallbackText = null) {
        return AddGeneratedText(RtfGeneratedTextKind.CurrentDate, fallbackText);
    }

    /// <summary>Adds a generated current date marker in long format.</summary>
    public RtfGeneratedText AddCurrentDateLong(string? fallbackText = null) {
        return AddGeneratedText(RtfGeneratedTextKind.CurrentDateLong, fallbackText);
    }

    /// <summary>Adds a generated current date marker in abbreviated format.</summary>
    public RtfGeneratedText AddCurrentDateAbbreviated(string? fallbackText = null) {
        return AddGeneratedText(RtfGeneratedTextKind.CurrentDateAbbreviated, fallbackText);
    }

    /// <summary>Adds a generated current time marker.</summary>
    public RtfGeneratedText AddCurrentTime(string? fallbackText = null) {
        return AddGeneratedText(RtfGeneratedTextKind.CurrentTime, fallbackText);
    }

    /// <summary>Adds an automatic note reference marker and attaches the supplied note to it.</summary>
    public RtfGeneratedText AddNoteReference(RtfNote note, string? fallbackText = null) {
        ArgumentNullException.ThrowIfNull(note);
        RtfGeneratedText generatedText = AddGeneratedText(RtfGeneratedTextKind.NoteReference, fallbackText);
        generatedText.Note = note;
        return generatedText;
    }

    /// <summary>Adds an embedded or linked object at the current paragraph position.</summary>
    public RtfObject AddObject(RtfObjectKind kind = RtfObjectKind.Unknown, byte[]? data = null) {
        var rtfObject = new RtfObject(kind, data);
        AddObject(rtfObject);
        return rtfObject;
    }

    /// <summary>Adds a drawing shape at the current paragraph position.</summary>
    public RtfShape AddShape() {
        var shape = new RtfShape();
        AddShape(shape);
        return shape;
    }

    /// <summary>Adds a picture from an image file; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="path">The image file.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
#pragma warning disable RS0026 // Each overload takes a different image source, so calls stay unambiguous.
    public RtfImage AddImage(string path, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null) =>
        AddImage(RtfImage.ReadAll(path), width, height, options);

    /// <summary>Adds a picture read from a stream; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="stream">The image stream, read from its current position. It stays open.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
    public RtfImage AddImage(Stream stream, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null) =>
        AddImage(RtfImage.ReadAll(stream), width, height, options);

    /// <summary>Adds a picture from encoded image bytes; the format is detected unless <paramref name="options"/> names it.</summary>
    /// <param name="bytes">The encoded image.</param>
    /// <param name="width">Display width, or null for the picture's own.</param>
    /// <param name="height">Display height, or null for the picture's own.</param>
    /// <param name="options">Alternative text and format, or null for the defaults.</param>
    public RtfImage AddImage(byte[] bytes, OfficeLength? width = null, OfficeLength? height = null, RtfImageOptions? options = null) {
#pragma warning restore RS0026
        var image = RtfImage.Create(bytes, width, height, options);
        AddImage(image);
        return image;
    }

    /// <summary>Adds a superscript footnote reference run with note text.</summary>
    public RtfRun AddFootnote(string referenceText, string noteText) {
        return AddNoteReference(referenceText, RtfNoteKind.Footnote, noteText);
    }

    /// <summary>Adds a superscript endnote reference run with note text.</summary>
    public RtfRun AddEndnote(string referenceText, string noteText) {
        return AddNoteReference(referenceText, RtfNoteKind.Endnote, noteText);
    }

    /// <summary>Adds an annotation reference run with note text.</summary>
    public RtfRun AddAnnotation(string referenceText, string noteText) {
        return AddNoteReference(referenceText, RtfNoteKind.Annotation, noteText);
    }

    /// <summary>Adds a line break at the current paragraph position.</summary>
    public RtfBreak AddLineBreak() {
        return AddBreak(RtfBreakKind.Line);
    }

    /// <summary>Adds a soft line break at the current paragraph position.</summary>
    public RtfBreak AddSoftLineBreak() {
        return AddBreak(RtfBreakKind.SoftLine);
    }

    /// <summary>Adds a page break at the current paragraph position.</summary>
    public RtfBreak AddPageBreak() {
        return AddBreak(RtfBreakKind.Page);
    }

    /// <summary>Adds a soft page break at the current paragraph position.</summary>
    public RtfBreak AddSoftPageBreak() {
        return AddBreak(RtfBreakKind.SoftPage);
    }

    /// <summary>Adds a column break at the current paragraph position.</summary>
    public RtfBreak AddColumnBreak() {
        return AddBreak(RtfBreakKind.Column);
    }

    /// <summary>Adds a tab stop to the paragraph.</summary>
    public RtfTabStop AddTabStop(OfficeLength position, RtfTabAlignment alignment = RtfTabAlignment.Left, RtfTabLeader leader = RtfTabLeader.None) {
        var tabStop = new RtfTabStop(position, alignment, leader);
        _tabStops.Add(tabStop);
        return tabStop;
    }

    internal void AddRun(RtfRun run) {
        run = run ?? throw new ArgumentNullException(nameof(run));
        _runs.Add(run);
        _inlines.Add(run);
    }

    internal void AddBookmarkMarker(RtfBookmarkMarker marker) {
        _inlines.Add(marker ?? throw new ArgumentNullException(nameof(marker)));
    }

    internal void AddField(RtfField field) {
        _inlines.Add(field ?? throw new ArgumentNullException(nameof(field)));
    }

    internal void AddGeneratedText(RtfGeneratedText generatedText) {
        _inlines.Add(generatedText ?? throw new ArgumentNullException(nameof(generatedText)));
    }

    internal void AddObject(RtfObject rtfObject) {
        _inlines.Add(rtfObject ?? throw new ArgumentNullException(nameof(rtfObject)));
    }

    internal void AddShape(RtfShape shape) {
        _inlines.Add(shape ?? throw new ArgumentNullException(nameof(shape)));
    }

    internal void AddImage(RtfImage image) {
        _inlines.Add(image ?? throw new ArgumentNullException(nameof(image)));
    }

    /// <summary>Adds an explicit break at the current paragraph position.</summary>
    public RtfBreak AddBreak(RtfBreakKind kind) {
        var rtfBreak = new RtfBreak(kind);
        _inlines.Add(rtfBreak);
        return rtfBreak;
    }

    internal void AddInline(IRtfInline inline) {
        switch (inline) {
            case RtfRun run:
                AddRun(run);
                break;
            case RtfBookmarkMarker marker:
                AddBookmarkMarker(marker);
                break;
            case RtfField field:
                AddField(field);
                break;
            case RtfGeneratedText generatedText:
                AddGeneratedText(new RtfGeneratedText(generatedText.Kind, generatedText.FallbackText) {
                    Note = generatedText.Note
                });
                break;
            case RtfObject rtfObject:
                AddObject(rtfObject);
                break;
            case RtfShape shape:
                AddShape(shape);
                break;
            case RtfImage image:
                AddImage(image);
                break;
            case RtfBreak rtfBreak:
                AddBreak(rtfBreak.Kind);
                break;
            default:
                throw new ArgumentException("Unsupported RTF inline type.", nameof(inline));
        }
    }

    internal void ReplaceTabStops(IEnumerable<RtfTabStop> tabStops) {
        _tabStops.Clear();
        foreach (RtfTabStop tabStop in tabStops) {
            _tabStops.Add(new RtfTabStop(tabStop.Position, tabStop.Alignment, tabStop.Leader));
        }
    }

    /// <summary>Sets paragraph alignment.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetAlignment(OfficeAlignment alignment) {
        Alignment = alignment;
        return this;
    }

    /// <summary>Sets explicit paragraph text direction.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetDirection(RtfTextDirection? direction) {
        Direction = direction;
        return this;
    }

    /// <summary>Sets the paragraph style id.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetStyle(int styleId) {
        StyleId = styleId;
        return this;
    }

    /// <summary>Marks the paragraph as a list item.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetList(int listId = 1, int level = 0, RtfListKind kind = RtfListKind.Bullet) {
        if (level < 0) throw new ArgumentOutOfRangeException(nameof(level), "List level cannot be negative.");
        ListId = listId;
        ListLevel = level;
        ListKind = kind;
        return this;
    }

    /// <summary>Configures Word 6/95 legacy paragraph numbering metadata.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetLegacyNumbering(Action<RtfLegacyNumbering> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        LegacyNumbering.Enabled = true;
        configure(LegacyNumbering);
        return this;
    }

    /// <summary>Sets plain fallback list marker text emitted in a <c>\listtext</c> destination.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetListText(string text) {
        var listText = new RtfParagraph();
        listText.AddText(text ?? string.Empty);
        ListText = listText;
        return this;
    }

    /// <summary>Configures rich fallback list marker content emitted in a <c>\listtext</c> destination.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetListText(Action<RtfParagraph> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        var listText = new RtfParagraph();
        configure(listText);
        ListText = listText;
        return this;
    }

    /// <summary>Clears fallback list marker text.</summary>
    public RtfParagraph ClearListText() {
        ListText = null;
        return this;
    }

    internal void SetParsedListText(RtfParagraph? listText) {
        ListText = listText;
    }

    /// <summary>Sets paragraph indentation.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetIndentation(OfficeLength? indentStart = null, OfficeLength? indentEnd = null, OfficeLength? firstLineIndent = null) {
        IndentStart = indentStart;
        IndentEnd = indentEnd;
        FirstLineIndent = firstLineIndent;
        return this;
    }

    /// <summary>Sets paragraph spacing before and after this paragraph.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetParagraphSpacing(OfficeLength? before = null, OfficeLength? after = null, bool? beforeAuto = null, bool? afterAuto = null) {
        SpacingBefore = before;
        SpacingAfter = after;
        SpacingBeforeAuto = beforeAuto;
        SpacingAfterAuto = afterAuto;
        return this;
    }

    /// <summary>Sets contextual paragraph spacing.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetContextualSpacing(bool? enabled = true) {
        ContextualSpacing = enabled;
        return this;
    }

    /// <summary>Sets automatic right-indent adjustment for document-grid layouts.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetAdjustRightIndent(bool? enabled = true) {
        AdjustRightIndent = enabled;
        return this;
    }

    /// <summary>Sets whether paragraph lines snap to the document line grid.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetSnapToLineGrid(bool? enabled = true) {
        SnapToLineGrid = enabled;
        return this;
    }

    /// <summary>Sets paragraph background shading to a one-based color table index.</summary>
    [PowerForge.Fluent.FluentMutator("BackgroundColorIndex")]
    internal RtfParagraph SetBackgroundColor(int? colorIndex) {
        BackgroundColorIndex = colorIndex;
        return this;
    }

    /// <summary>Sets paragraph shading color and pattern metadata.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetShading(int? backgroundColorIndex, int? foregroundColorIndex = null, int? patternPercent = null, RtfShadingPattern pattern = RtfShadingPattern.None) {
        BackgroundColorIndex = backgroundColorIndex;
        ShadingForegroundColorIndex = foregroundColorIndex;
        ShadingPatternPercent = patternPercent;
        ShadingPattern = pattern;
        return this;
    }

    /// <summary>Sets paragraph pagination controls.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetPagination(bool? pageBreakBefore = null, bool? keepWithNext = null, bool? keepLinesTogether = null, bool? widowControl = null, bool? suppressLineNumbers = null, bool? autoHyphenation = null) {
        if (pageBreakBefore.HasValue) {
            PageBreakBefore = pageBreakBefore.Value;
        }

        if (keepWithNext.HasValue) {
            KeepWithNext = keepWithNext.Value;
        }

        if (keepLinesTogether.HasValue) {
            KeepLinesTogether = keepLinesTogether.Value;
        }

        if (suppressLineNumbers.HasValue) {
            SuppressLineNumbers = suppressLineNumbers.Value;
        }

        AutoHyphenation = autoHyphenation;
        WidowControl = widowControl;
        return this;
    }

    /// <summary>Sets the paragraph outline level.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetOutlineLevel(int? outlineLevel) {
        OutlineLevel = outlineLevel;
        return this;
    }

    /// <summary>Sets the paragraph revision save identifier represented by <c>\pararsid</c>.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetRevisionSaveId(int? id) {
        if (id.HasValue && id.Value < 0) throw new ArgumentOutOfRangeException(nameof(id), "Paragraph revision save id cannot be negative.");
        RevisionSaveId = id;
        return this;
    }

    /// <summary>Configures absolute positioning frame metadata for this paragraph.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetFrame(Action<RtfParagraphFrame> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(Frame);
        return this;
    }

    /// <summary>Sets paragraph border formatting for one side.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfParagraph SetBorder(RtfParagraphBorderSide side, RtfBorderStyle style, OfficeLength? width = null, int? colorIndex = null) {
        RtfParagraphBorder border = GetBorder(side);
        border.Style = style;
        border.Width = width;
        border.ColorIndex = colorIndex;
        return this;
    }

    /// <summary>Returns plain text for the paragraph.</summary>
    public string ToPlainText() {
        var builder = new StringBuilder();
        foreach (IRtfInline inline in _inlines) {
            switch (inline) {
                case RtfRun run:
                    builder.Append(run.Text);
                    break;
                case RtfField field:
                    builder.Append(field.ToPlainText());
                    break;
                case RtfGeneratedText generatedText:
                    builder.Append(generatedText.ToPlainText());
                    break;
                case RtfObject rtfObject:
                    builder.Append(rtfObject.ToPlainText());
                    break;
                case RtfShape shape:
                    builder.Append(shape.ToPlainText());
                    break;
                case RtfBreak rtfBreak:
                    builder.Append(GetBreakText(rtfBreak.Kind));
                    break;
            }
        }

        return builder.ToString();
    }

    internal static string GetBreakText(RtfBreakKind kind) {
        switch (kind) {
            case RtfBreakKind.SoftPage:
            case RtfBreakKind.Page:
                return "\f";
            case RtfBreakKind.Column:
                return "\v";
            case RtfBreakKind.SoftLine:
            default:
                return Environment.NewLine;
        }
    }

    private RtfParagraphBorder GetBorder(RtfParagraphBorderSide side) {
        switch (side) {
            case RtfParagraphBorderSide.Top:
                return TopBorder;
            case RtfParagraphBorderSide.Left:
                return LeftBorder;
            case RtfParagraphBorderSide.Bottom:
                return BottomBorder;
            case RtfParagraphBorderSide.Between:
                return BetweenBorder;
            default:
                return RightBorder;
        }
    }

    private RtfRun AddNoteReference(string referenceText, RtfNoteKind kind, string noteText) {
        var note = new RtfNote(kind);
        note.AddParagraph(noteText);
        RtfRun run = AddText(referenceText);
        run.Note = note;
        if (kind == RtfNoteKind.Footnote || kind == RtfNoteKind.Endnote) {
            run.VerticalPosition = RtfVerticalPosition.Superscript;
        }

        return run;
    }

    private RtfBookmarkMarker AddBookmarkMarker(RtfBookmarkMarkerKind kind, string name) {
        var marker = new RtfBookmarkMarker(kind, name);
        _inlines.Add(marker);
        return marker;
    }

    internal RtfDocument? ColorOwner { get; set; }

    void IRtfColorElement.BindColors(RtfDocument document) {
        ColorOwner = document;
        _backgroundColorIndex = RtfColorSlot.Bind(document, _backgroundColorIndex, _backgroundColor);
        _shadingForegroundColorIndex = RtfColorSlot.Bind(document, _shadingForegroundColorIndex, _shadingForegroundColor);
        ((IRtfColorElement)LegacyNumbering).BindColors(document);
        ((IRtfColorElement)TopBorder).BindColors(document);
        ((IRtfColorElement)LeftBorder).BindColors(document);
        ((IRtfColorElement)BottomBorder).BindColors(document);
        ((IRtfColorElement)RightBorder).BindColors(document);
        ((IRtfColorElement)BetweenBorder).BindColors(document);
    }
}
