namespace OfficeIMO.Rtf;

/// <summary>
/// Minimal semantic representation of an RTF stylesheet entry.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfStyle : IRtfColorElement {
    private List<RtfTabStop> _tabStops = new List<RtfTabStop>();

    /// <summary>Creates a stylesheet entry.</summary>
    public RtfStyle(int id, string name, RtfStyleKind kind = RtfStyleKind.Paragraph) {
        Id = id;
        Name = string.IsNullOrWhiteSpace(name) ? "Style " + id.ToString(CultureInfo.InvariantCulture) : name;
        Kind = kind;
    }

    /// <summary>RTF style id.</summary>
    public int Id { get; internal set; }

    /// <summary>Human-readable style name.</summary>
    public string Name { get; set; }

    /// <summary>The identifier the style had in the format it was converted from. RTF files do not store it.</summary>
    internal string? SourceId { get; set; }

    /// <summary>Style kind.</summary>
    public RtfStyleKind Kind {
        get => _kind;
        set {
            _kind = value;
            IndexOwner?.ResetStyleIndex();
        }
    }

    private RtfStyleKind _kind;

    /// <summary>The document whose style index holds this style under its current kind.</summary>
    internal RtfDocument? IndexOwner { get; set; }

    /// <summary>Optional base style id.</summary>
    public int? BasedOnStyleId { get; set; }

    /// <summary>Optional next paragraph style id.</summary>
    public int? NextStyleId { get; set; }

    /// <summary>Optional linked style id.</summary>
    public int? LinkedStyleId { get; set; }

    /// <summary>Optional list-instance reference inherited by paragraphs using this style.</summary>
    public int? ListId { get; set; }

    /// <summary>Optional zero-based list level inherited by paragraphs using this style.</summary>
    public int? ListLevel { get; set; }

    /// <summary>Optional shortcut key metadata from the stylesheet <c>{\*\keycode ...}</c> group.</summary>
    public RtfStyleKeyCode? KeyCode { get; set; }

    /// <summary>Whether the style is marked as additive.</summary>
    public bool Additive { get; set; }

    /// <summary>Whether this style automatically updates from document content.</summary>
    public bool AutoUpdate { get; set; }

    /// <summary>Whether this style is hidden from style lists.</summary>
    public bool Hidden { get; set; }

    /// <summary>Whether this style is locked against modification.</summary>
    public bool Locked { get; set; }

    /// <summary>Whether this style is marked as a personal e-mail style.</summary>
    public bool Personal { get; set; }

    /// <summary>Whether this style is marked as an e-mail compose style.</summary>
    public bool Compose { get; set; }

    /// <summary>Whether this style is marked as an e-mail reply style.</summary>
    public bool Reply { get; set; }

    /// <summary>Whether this style is semi-hidden.</summary>
    public bool SemiHidden { get; set; }

    /// <summary>Whether this style is unhidden after use.</summary>
    public bool UnhideWhenUsed { get; set; }

    /// <summary>Whether this style appears in quick style galleries.</summary>
    public bool QuickFormat { get; set; }

    /// <summary>Optional style priority.</summary>
    public int? Priority { get; set; }

    /// <summary>Optional style revision save id.</summary>
    public int? RevisionSaveId { get; set; }

    /// <summary>Optional direct bold setting carried by the stylesheet entry.</summary>
    public bool? Bold { get; set; }

    /// <summary>Optional direct italic setting carried by the stylesheet entry.</summary>
    public bool? Italic { get; set; }

    /// <summary>Optional hidden-text formatting represented by <c>\v</c>. This is separate from style-list visibility.</summary>
    public bool? TextHidden { get; set; }

    /// <summary>Optional direct underline setting carried by the stylesheet entry.</summary>
    public OfficeTextDecorationStyle? UnderlineStyle {
        get => _underlineStyle;
        set => _underlineStyle = RtfRun.ValidateUnderline(value);
    }

    private OfficeTextDecorationStyle? _underlineStyle;

    /// <summary>Optional direct font size in points carried by the stylesheet entry.</summary>
    public OfficeLength? FontSize { get; set; }

    /// <summary>Optional direct font id carried by the stylesheet entry.</summary>
    public int? FontId { get; set; }

    private int? _foregroundColorIndex;
    private OfficeColor? _foregroundColor;

    /// <summary>Text colour, or <see langword="null"/> for the inherited or automatic colour.</summary>
    public OfficeColor? Color {
        get => RtfColorSlot.Get(ColorOwner, _foregroundColorIndex, _foregroundColor);
        set { _foregroundColor = value; _foregroundColorIndex = null; }
    }

    // The one-based colour table index written to RTF; setting it replaces a colour set through Color.
    internal int? ForegroundColorIndex { get => _foregroundColorIndex; set { _foregroundColorIndex = value; _foregroundColor = null; } }

    private int? _highlightColorIndex;
    private OfficeColor? _highlightColor;

    /// <summary>Highlight colour behind the text, or <see langword="null"/> for none or inherited.</summary>
    public OfficeColor? HighlightColor {
        get => RtfColorSlot.Get(ColorOwner, _highlightColorIndex, _highlightColor);
        set { _highlightColor = value; _highlightColorIndex = null; }
    }

    // The one-based colour table index written to RTF; setting it replaces a colour set through HighlightColor.
    internal int? HighlightColorIndex { get => _highlightColorIndex; set { _highlightColorIndex = value; _highlightColor = null; } }

    /// <summary>Paragraph tab stops carried by the stylesheet entry.</summary>
    public IReadOnlyList<RtfTabStop> TabStops => _tabStops.AsReadOnly();

    /// <summary>Optional direct paragraph alignment carried by the stylesheet entry.</summary>
    public OfficeAlignment? Alignment { get; set; }

    /// <summary>Optional direct paragraph text direction carried by the stylesheet entry.</summary>
    public RtfTextDirection? ParagraphDirection { get; set; }

    /// <summary>Optional start (left) paragraph indentation carried by the stylesheet entry.</summary>
    public OfficeLength? IndentStart { get; set; }

    /// <summary>Optional end (right) paragraph indentation carried by the stylesheet entry.</summary>
    public OfficeLength? IndentEnd { get; set; }

    /// <summary>Optional first-line paragraph indentation carried by the stylesheet entry.</summary>
    public OfficeLength? FirstLineIndent { get; set; }

    /// <summary>Optional space before paragraph carried by the stylesheet entry.</summary>
    public OfficeLength? SpacingBefore { get; set; }

    /// <summary>Optional space after paragraph carried by the stylesheet entry.</summary>
    public OfficeLength? SpacingAfter { get; set; }

    /// <summary>Optional automatic space-before setting carried by the stylesheet entry.</summary>
    public bool? SpacingBeforeAuto { get; set; }

    /// <summary>Optional automatic space-after setting carried by the stylesheet entry.</summary>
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

    /// <summary>Optional raw paragraph shading percentage carried by the stylesheet entry.</summary>
    public int? ShadingPatternPercent { get; set; }

    /// <summary>Optional paragraph shading pattern carried by the stylesheet entry.</summary>
    public RtfShadingPattern ShadingPattern { get; set; } = RtfShadingPattern.None;

    /// <summary>Top paragraph border carried by the stylesheet entry.</summary>
    public RtfParagraphBorder TopBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Left paragraph border carried by the stylesheet entry.</summary>
    public RtfParagraphBorder LeftBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Bottom paragraph border carried by the stylesheet entry.</summary>
    public RtfParagraphBorder BottomBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Right paragraph border carried by the stylesheet entry.</summary>
    public RtfParagraphBorder RightBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Border between adjacent paragraphs that have the same borders and indents carried by the stylesheet entry.</summary>
    public RtfParagraphBorder BetweenBorder { get; private set; } = new RtfParagraphBorder();

    /// <summary>Optional page-break-before setting carried by the stylesheet entry.</summary>
    public bool? PageBreakBefore { get; set; }

    /// <summary>Optional keep-with-next setting carried by the stylesheet entry.</summary>
    public bool? KeepWithNext { get; set; }

    /// <summary>Optional keep-lines-together setting carried by the stylesheet entry.</summary>
    public bool? KeepLinesTogether { get; set; }

    /// <summary>Optional line-number suppression setting carried by the stylesheet entry.</summary>
    public bool? SuppressLineNumbers { get; set; }

    /// <summary>Optional paragraph automatic hyphenation setting carried by the stylesheet entry.</summary>
    public bool? AutoHyphenation { get; set; }

    /// <summary>Optional contextual spacing setting carried by the stylesheet entry.</summary>
    public bool? ContextualSpacing { get; set; }

    /// <summary>Optional automatic right-indent adjustment setting carried by the stylesheet entry.</summary>
    public bool? AdjustRightIndent { get; set; }

    /// <summary>Optional snap-to-line-grid setting carried by the stylesheet entry.</summary>
    public bool? SnapToLineGrid { get; set; }

    /// <summary>Optional widow/orphan control setting carried by the stylesheet entry.</summary>
    public bool? WidowControl { get; set; }

    /// <summary>Optional paragraph outline level carried by the stylesheet entry.</summary>
    public int? OutlineLevel { get; set; }

    /// <summary>Word 6/95 legacy paragraph numbering metadata carried by this stylesheet entry.</summary>
    [PowerForge.Fluent.NoFluent]
    public RtfLegacyNumbering LegacyNumbering { get; private set; } = new RtfLegacyNumbering();

    /// <summary>Absolute positioning, text wrapping, and drop-cap metadata carried by the stylesheet entry.</summary>
    [PowerForge.Fluent.NoFluent]
    public RtfParagraphFrame Frame { get; private set; } = new RtfParagraphFrame();

    /// <summary>Table row and cell formatting carried by a table stylesheet entry.</summary>
    public RtfTableRow TableRowFormat { get; private set; } = new RtfTableRow();

    /// <summary>Adds a paragraph tab stop to this stylesheet entry.</summary>
    public RtfTabStop AddTabStop(OfficeLength position, RtfTabAlignment alignment = RtfTabAlignment.Left, RtfTabLeader leader = RtfTabLeader.None) {
        var tabStop = new RtfTabStop(position, alignment, leader);
        _tabStops.Add(tabStop);
        return tabStop;
    }

    /// <summary>Sets paragraph border formatting for one stylesheet side.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfStyle SetBorder(RtfParagraphBorderSide side, RtfBorderStyle style, OfficeLength? width = null, int? colorIndex = null) {
        RtfParagraphBorder border = GetBorder(side);
        border.Style = style;
        border.Width = width;
        border.ColorIndex = colorIndex;
        return this;
    }

    /// <summary>Configures absolute positioning frame metadata for this stylesheet entry.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfStyle SetFrame(Action<RtfParagraphFrame> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        configure(Frame);
        return this;
    }

    /// <summary>Configures Word 6/95 legacy paragraph numbering metadata for this style.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfStyle SetLegacyNumbering(Action<RtfLegacyNumbering> configure) {
        ArgumentNullException.ThrowIfNull(configure);
        LegacyNumbering.Enabled = true;
        configure(LegacyNumbering);
        return this;
    }

    internal void ReplaceTabStops(IEnumerable<RtfTabStop> tabStops) {
        _tabStops.Clear();
        foreach (RtfTabStop tabStop in tabStops) {
            _tabStops.Add(new RtfTabStop(tabStop.Position, tabStop.Alignment, tabStop.Leader));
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

    internal RtfDocument? ColorOwner { get; set; }

    void IRtfColorElement.BindColors(RtfDocument document) {
        ColorOwner = document;
        _foregroundColorIndex = RtfColorSlot.Bind(document, _foregroundColorIndex, _foregroundColor);
        _highlightColorIndex = RtfColorSlot.Bind(document, _highlightColorIndex, _highlightColor);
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
