namespace OfficeIMO.Rtf;

/// <summary>
/// RTF table row.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfTableRow : IRtfColorElement {
    private List<RtfTableCell> _cells = new List<RtfTableCell>();

    /// <summary>Cells in the row.</summary>
    public IReadOnlyList<RtfTableCell> Cells => _cells.AsReadOnly();

    /// <summary>Whether this row repeats as a table header.</summary>
    public bool RepeatHeader { get; set; }

    /// <summary>Whether this row should be kept together on one page, represented by <c>\trkeep</c>.</summary>
    public bool KeepTogether { get; set; }

    /// <summary>Whether this row should be kept with the following row, represented by <c>\trkeepfollow</c>.</summary>
    public bool KeepWithNext { get; set; }

    /// <summary>Optional AutoFit toggle for this row, represented by <c>\trautofit</c>.</summary>
    public bool? AutoFit { get; set; }

    /// <summary>Optional table row reading order, represented by <c>\ltrrow</c> or <c>\rtlrow</c>.</summary>
    public RtfTableRowDirection? Direction { get; set; }

    /// <summary>Preferred row height.</summary>
    public OfficeLength? Height { get; set; }

    /// <summary>Half of the inter-cell gap represented by <c>\trgaph</c>.</summary>
    public OfficeLength? CellGap { get; set; }

    /// <summary>Left row indent represented by <c>\trleft</c>.</summary>
    public OfficeLength? LeftIndent { get; set; }

    /// <summary>Optional row alignment represented by <c>\trql</c>, <c>\trqc</c>, or <c>\trqr</c>.</summary>
    public OfficeHorizontalAlignment? Alignment { get; set; }

    /// <summary>Preferred table width: a length, a percentage or automatic, carried by <c>\trwWidth</c>. Null means not specified.</summary>
    public RtfTableWidth? PreferredWidth {
        get => RtfTableWidth.FromNative(PreferredWidthValue, PreferredWidthUnit);
        set => (PreferredWidthValue, PreferredWidthUnit) = RtfTableWidth.ToNative(value);
    }

    // The width and unit controls as written; a value without a unit is kept for round trips.
    internal int? PreferredWidthValue { get; set; }

    internal RtfTableWidthUnit? PreferredWidthUnit { get; set; }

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

    /// <summary>Raw RTF <c>\trpat</c> table row shading pattern value.</summary>
    public int? ShadingPatternValue { get; set; }

    /// <summary>Raw RTF <c>\trshdng</c> value, where 10000 represents 100 percent.</summary>
    public int? ShadingPatternPercent { get; set; }

    /// <summary>Named RTF table row shading pattern.</summary>
    public RtfShadingPattern ShadingPattern { get; set; } = RtfShadingPattern.None;

    /// <summary>Default top cell padding for this row.</summary>
    public OfficeLength? PaddingTop { get; set; }

    /// <summary>Default left cell padding for this row.</summary>
    public OfficeLength? PaddingLeft { get; set; }

    /// <summary>Default bottom cell padding for this row.</summary>
    public OfficeLength? PaddingBottom { get; set; }

    /// <summary>Default right cell padding for this row.</summary>
    public OfficeLength? PaddingRight { get; set; }

    /// <summary>Default top cell spacing for this row.</summary>
    public OfficeLength? SpacingTop { get; set; }

    /// <summary>Default left cell spacing for this row.</summary>
    public OfficeLength? SpacingLeft { get; set; }

    /// <summary>Default bottom cell spacing for this row.</summary>
    public OfficeLength? SpacingBottom { get; set; }

    /// <summary>Default right cell spacing for this row.</summary>
    public OfficeLength? SpacingRight { get; set; }

    /// <summary>Whether this positioned row should avoid overlapping similar floating tables, represented by <c>\tabsnoovrlp</c>.</summary>
    public bool NoOverlap { get; set; }

    /// <summary>Horizontal positioning reference frame for this row.</summary>
    public RtfFrameHorizontalAnchor? HorizontalAnchor { get; set; }

    /// <summary>Vertical positioning reference frame for this row.</summary>
    public RtfFrameVerticalAnchor? VerticalAnchor { get; set; }

    /// <summary>Horizontal table placement mode for this row.</summary>
    public RtfFrameHorizontalPosition? HorizontalPosition { get; set; }

    /// <summary>Horizontal position value for absolute placement modes.</summary>
    public OfficeLength? HorizontalOffset { get; set; }

    /// <summary>Vertical table placement mode for this row.</summary>
    public RtfFrameVerticalPosition? VerticalPosition { get; set; }

    /// <summary>Vertical position value for absolute placement modes.</summary>
    public OfficeLength? VerticalOffset { get; set; }

    /// <summary>Distance between surrounding text and the left edge of a positioned table.</summary>
    public OfficeLength? TextWrapLeft { get; set; }

    /// <summary>Distance between surrounding text and the right edge of a positioned table.</summary>
    public OfficeLength? TextWrapRight { get; set; }

    /// <summary>Distance between surrounding text and the top edge of a positioned table.</summary>
    public OfficeLength? TextWrapTop { get; set; }

    /// <summary>Distance between surrounding text and the bottom edge of a positioned table.</summary>
    public OfficeLength? TextWrapBottom { get; set; }

    /// <summary>Top row border.</summary>
    public RtfTableRowBorder TopBorder { get; private set; } = new RtfTableRowBorder();

    /// <summary>Left row border.</summary>
    public RtfTableRowBorder LeftBorder { get; private set; } = new RtfTableRowBorder();

    /// <summary>Bottom row border.</summary>
    public RtfTableRowBorder BottomBorder { get; private set; } = new RtfTableRowBorder();

    /// <summary>Right row border.</summary>
    public RtfTableRowBorder RightBorder { get; private set; } = new RtfTableRowBorder();

    /// <summary>Horizontal inside row border.</summary>
    public RtfTableRowBorder HorizontalBorder { get; private set; } = new RtfTableRowBorder();

    /// <summary>Vertical inside row border.</summary>
    public RtfTableRowBorder VerticalBorder { get; private set; } = new RtfTableRowBorder();

    /// <summary>Sets the row alignment.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetAlignment(OfficeHorizontalAlignment? alignment) {
        Alignment = alignment;
        return this;
    }

    /// <summary>Sets the row AutoFit toggle.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetAutoFit(bool? autoFit) {
        AutoFit = autoFit;
        return this;
    }

    /// <summary>Sets the row reading order.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetDirection(RtfTableRowDirection? direction) {
        Direction = direction;
        return this;
    }

    /// <summary>Sets row background shading to a one-based color table index.</summary>
    [PowerForge.Fluent.FluentMutator("BackgroundColorIndex")]
    internal RtfTableRow SetBackgroundColor(int? colorIndex) {
        BackgroundColorIndex = colorIndex;
        return this;
    }

    /// <summary>Sets row shading color and pattern metadata.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetShading(
        int? backgroundColorIndex,
        int? foregroundColorIndex = null,
        int? patternValue = null,
        int? patternPercent = null,
        RtfShadingPattern pattern = RtfShadingPattern.None) {
        BackgroundColorIndex = backgroundColorIndex;
        ShadingForegroundColorIndex = foregroundColorIndex;
        ShadingPatternValue = patternValue;
        ShadingPatternPercent = patternPercent;
        ShadingPattern = pattern;
        return this;
    }

    /// <summary>Sets default row cell padding.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetPadding(OfficeLength? top = null, OfficeLength? left = null, OfficeLength? bottom = null, OfficeLength? right = null) {
        PaddingTop = top;
        PaddingLeft = left;
        PaddingBottom = bottom;
        PaddingRight = right;
        return this;
    }

    /// <summary>Sets default row cell spacing.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetSpacing(OfficeLength? top = null, OfficeLength? left = null, OfficeLength? bottom = null, OfficeLength? right = null) {
        SpacingTop = top;
        SpacingLeft = left;
        SpacingBottom = bottom;
        SpacingRight = right;
        return this;
    }

    /// <summary>Sets the positioned table row anchors.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetPositionAnchors(RtfFrameHorizontalAnchor? horizontalAnchor, RtfFrameVerticalAnchor? verticalAnchor) {
        HorizontalAnchor = horizontalAnchor;
        VerticalAnchor = verticalAnchor;
        return this;
    }

    /// <summary>Sets the positioned table row placement modes.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetPosition(
        RtfFrameHorizontalPosition? horizontalPosition = null,
        OfficeLength? horizontalOffset = null,
        RtfFrameVerticalPosition? verticalPosition = null,
        OfficeLength? verticalOffset = null) {
        HorizontalPosition = horizontalPosition;
        HorizontalOffset = horizontalOffset;
        VerticalPosition = verticalPosition;
        VerticalOffset = verticalOffset;
        return this;
    }

    /// <summary>Sets positioned table row text wrapping distances.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableRow SetTextWrapDistances(OfficeLength? left = null, OfficeLength? right = null, OfficeLength? top = null, OfficeLength? bottom = null) {
        TextWrapLeft = left;
        TextWrapRight = right;
        TextWrapTop = top;
        TextWrapBottom = bottom;
        return this;
    }

    /// <summary>Adds a cell.</summary>
    public RtfTableCell AddCell(OfficeLength? rightBoundary = null) {
        var cell = new RtfTableCell {
            RightBoundary = rightBoundary
        };
        _cells.Add(cell);
        return cell;
    }

    /// <summary>Gets one of the row borders.</summary>
    public RtfTableRowBorder GetBorder(RtfTableRowBorderSide side) {
        switch (side) {
            case RtfTableRowBorderSide.Top:
                return TopBorder;
            case RtfTableRowBorderSide.Left:
                return LeftBorder;
            case RtfTableRowBorderSide.Bottom:
                return BottomBorder;
            case RtfTableRowBorderSide.Right:
                return RightBorder;
            case RtfTableRowBorderSide.Horizontal:
                return HorizontalBorder;
            default:
                return VerticalBorder;
        }
    }

    internal RtfDocument? ColorOwner { get; set; }

    void IRtfColorElement.BindColors(RtfDocument document) {
        ColorOwner = document;
        _backgroundColorIndex = RtfColorSlot.Bind(document, _backgroundColorIndex, _backgroundColor);
        _shadingForegroundColorIndex = RtfColorSlot.Bind(document, _shadingForegroundColorIndex, _shadingForegroundColor);
        ((IRtfColorElement)TopBorder).BindColors(document);
        ((IRtfColorElement)LeftBorder).BindColors(document);
        ((IRtfColorElement)BottomBorder).BindColors(document);
        ((IRtfColorElement)RightBorder).BindColors(document);
        ((IRtfColorElement)HorizontalBorder).BindColors(document);
        ((IRtfColorElement)VerticalBorder).BindColors(document);
    }
}
