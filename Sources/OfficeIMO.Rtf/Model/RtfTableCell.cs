namespace OfficeIMO.Rtf;

/// <summary>
/// RTF table cell.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class RtfTableCell {
    private List<RtfParagraph> _paragraphs = new List<RtfParagraph>();
    private List<IRtfBlock> _blocks = new List<IRtfBlock>();

    /// <summary>Paragraphs in the cell.</summary>
    public IReadOnlyList<RtfParagraph> Paragraphs => _paragraphs.AsReadOnly();

    /// <summary>Ordered cell blocks, including paragraphs and nested tables.</summary>
    public IReadOnlyList<IRtfBlock> Blocks => _blocks.AsReadOnly();

    /// <summary>Right cell boundary in twips.</summary>
    public int? RightBoundaryTwips { get; set; }

    /// <summary>Horizontal merge marker.</summary>
    public RtfTableCellMerge HorizontalMerge { get; set; }

    /// <summary>Vertical merge marker.</summary>
    public RtfTableCellMerge VerticalMerge { get; set; }

    /// <summary>One-based color table index used for cell background shading.</summary>
    public int? BackgroundColorIndex { get; set; }

    /// <summary>One-based color table index used for cell pattern foreground shading.</summary>
    public int? ShadingForegroundColorIndex { get; set; }

    /// <summary>Raw RTF <c>\clshdng</c> value, where 10000 represents 100 percent.</summary>
    public int? ShadingPatternPercent { get; set; }

    /// <summary>Named RTF cell shading pattern.</summary>
    public RtfShadingPattern ShadingPattern { get; set; } = RtfShadingPattern.None;

    /// <summary>Vertical alignment for cell content.</summary>
    public RtfTableCellVerticalAlignment? VerticalAlignment { get; set; }

    /// <summary>Text flow for cell content.</summary>
    public RtfTableCellTextFlow? TextFlow { get; set; }

    /// <summary>Preferred cell width value carried by <c>\clwWidth</c>.</summary>
    [PowerForge.Fluent.NoFluent]
    public int? PreferredWidth { get; set; }

    /// <summary>Preferred cell width unit carried by <c>\clftsWidth</c>.</summary>
    public RtfTableWidthUnit? PreferredWidthUnit { get; set; }

    /// <summary>Whether the end-of-cell mark is hidden, represented by <c>\clhidemark</c>.</summary>
    public bool HideCellMark { get; set; }

    /// <summary>Whether text should not wrap inside the cell, represented by <c>\clNoWrap</c>.</summary>
    public bool NoWrap { get; set; }

    /// <summary>Whether text is compressed to fit within the cell width, represented by <c>\clFitText</c>.</summary>
    public bool FitText { get; set; }

    /// <summary>Top cell padding in twips.</summary>
    public int? PaddingTopTwips { get; set; }

    /// <summary>Left cell padding in twips.</summary>
    public int? PaddingLeftTwips { get; set; }

    /// <summary>Bottom cell padding in twips.</summary>
    public int? PaddingBottomTwips { get; set; }

    /// <summary>Right cell padding in twips.</summary>
    public int? PaddingRightTwips { get; set; }

    /// <summary>Top cell border.</summary>
    public RtfTableCellBorder TopBorder { get; private set; } = new RtfTableCellBorder();

    /// <summary>Left cell border.</summary>
    public RtfTableCellBorder LeftBorder { get; private set; } = new RtfTableCellBorder();

    /// <summary>Bottom cell border.</summary>
    public RtfTableCellBorder BottomBorder { get; private set; } = new RtfTableCellBorder();

    /// <summary>Right cell border.</summary>
    public RtfTableCellBorder RightBorder { get; private set; } = new RtfTableCellBorder();

    /// <summary>Diagonal cell border from top-left to bottom-right.</summary>
    public RtfTableCellBorder TopLeftToBottomRightBorder { get; private set; } = new RtfTableCellBorder();

    /// <summary>Diagonal cell border from top-right to bottom-left.</summary>
    public RtfTableCellBorder TopRightToBottomLeftBorder { get; private set; } = new RtfTableCellBorder();

    /// <summary>Sets cell padding in twips.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableCell SetPadding(int? topTwips = null, int? leftTwips = null, int? bottomTwips = null, int? rightTwips = null) {
        PaddingTopTwips = topTwips;
        PaddingLeftTwips = leftTwips;
        PaddingBottomTwips = bottomTwips;
        PaddingRightTwips = rightTwips;
        return this;
    }

    /// <summary>Sets cell background shading to a one-based color table index.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableCell SetBackgroundColor(int? colorIndex) {
        BackgroundColorIndex = colorIndex;
        return this;
    }

    /// <summary>Sets cell shading color and pattern metadata.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableCell SetShading(int? backgroundColorIndex, int? foregroundColorIndex = null, int? patternPercent = null, RtfShadingPattern pattern = RtfShadingPattern.None) {
        BackgroundColorIndex = backgroundColorIndex;
        ShadingForegroundColorIndex = foregroundColorIndex;
        ShadingPatternPercent = patternPercent;
        ShadingPattern = pattern;
        return this;
    }

    /// <summary>Sets the cell text flow.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableCell SetTextFlow(RtfTableCellTextFlow? textFlow) {
        TextFlow = textFlow;
        return this;
    }

    /// <summary>Sets the preferred cell width.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableCell SetPreferredWidth(int? width, RtfTableWidthUnit? unit = null) {
        PreferredWidth = width;
        PreferredWidthUnit = unit;
        return this;
    }

    /// <summary>Sets whether the end-of-cell mark is hidden.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableCell SetHideCellMark(bool hidden = true) {
        HideCellMark = hidden;
        return this;
    }

    /// <summary>Sets whether text should not wrap inside the cell.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableCell SetNoWrap(bool noWrap = true) {
        NoWrap = noWrap;
        return this;
    }

    /// <summary>Sets whether text is compressed to fit within the cell width.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal RtfTableCell SetFitText(bool fitText = true) {
        FitText = fitText;
        return this;
    }

    /// <summary>Adds a paragraph to the cell.</summary>
    public RtfParagraph AddParagraph(string? text = null) {
        var paragraph = new RtfParagraph();
        if (!string.IsNullOrEmpty(text)) {
            paragraph.AddText(text!);
        }

        _paragraphs.Add(paragraph);
        _blocks.Add(paragraph);
        return paragraph;
    }

    /// <summary>Adds a nested table to the cell.</summary>
    public RtfTable AddTable(int rows, int columns) {
        if (rows < 0) throw new ArgumentOutOfRangeException(nameof(rows), "Row count cannot be negative.");
        if (columns <= 0) throw new ArgumentOutOfRangeException(nameof(columns), "Column count must be greater than zero.");
        var table = new RtfTable();
        for (int rowIndex = 0; rowIndex < rows; rowIndex++) {
            RtfTableRow row = table.AddRow();
            for (int columnIndex = 0; columnIndex < columns; columnIndex++) {
                row.AddCell((columnIndex + 1) * 2400);
            }
        }

        _blocks.Add(table);
        return table;
    }

    internal void AddParsedParagraph(RtfParagraph paragraph) {
        RtfParagraph value = paragraph ?? throw new ArgumentNullException(nameof(paragraph));
        _paragraphs.Add(value);
        _blocks.Add(value);
    }

    internal void AddParsedTable(RtfTable table) {
        _blocks.Add(table ?? throw new ArgumentNullException(nameof(table)));
    }
}
