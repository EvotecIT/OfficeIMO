using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Updates a Word table cell's text, content, geometry, spans and layout flags.</summary>
/// <para>Select the cell by passing it, by -Table with one-based -Row and -Column, or by -Row and -Column inside WordTable.
/// A Content block runs inside the cell, so paragraphs, lists, images and nested tables are added to it.</para>
/// <example>
///   <summary>Add nested content to a table cell.</summary>
///   <code>WordTable -InputObject $Rows { WordTableCell -Row 2 -Column 1 { WordParagraph { WordText 'Details' } } }</code>
///   <para>Targets the cell in the second row and first column and writes text inside it.</para>
/// </example>
/// <example>
///   <summary>Merge a header cell across three columns.</summary>
///   <code>Set-OfficeWordTableCell -Table $table -Row 1 -Column 1 -ColumnSpan 3 -Text 'Quarter totals' -BackgroundColor '#dbe8ff'</code>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeWordTableCell", DefaultParameterSetName = ContextSet)]
[OutputType(typeof(WordTableCell))]
[Alias("WordTableCell")]
public sealed class SetOfficeWordTableCellCommand : OfficeCmdlet {
    private const string CellSet = "Cell";
    private const string TableSet = "Table";
    private const string ContextSet = "Context";

    /// <summary>Cell to update.</summary>
    [Parameter(ParameterSetName = CellSet, Mandatory = true, ValueFromPipeline = true)]
    public WordTableCell? Cell { get; set; }

    /// <summary>Table that holds the cell; omission inside WordTable uses the current table.</summary>
    [Parameter(ParameterSetName = TableSet, Mandatory = true, ValueFromPipeline = true)]
    public WordTable? Table { get; set; }

    /// <summary>One-based row of the cell.</summary>
    [Parameter(ParameterSetName = TableSet, Mandatory = true)]
    [Parameter(ParameterSetName = ContextSet, Mandatory = true)]
    [ValidateRange(1, int.MaxValue)]
    public int Row { get; set; }

    /// <summary>One-based column of the cell.</summary>
    [Parameter(ParameterSetName = TableSet, Mandatory = true)]
    [Parameter(ParameterSetName = ContextSet, Mandatory = true)]
    [ValidateRange(1, int.MaxValue)]
    public int Column { get; set; }

    /// <summary>DSL content executed inside the cell, after Text is written.</summary>
    [Parameter(Position = 0)]
    public ScriptBlock? Content { get; set; }

    /// <summary>Text that replaces the cell's paragraphs.</summary>
    [Parameter, AllowNull]
    public string? Text { get; set; }
    /// <summary>Top cell margin.</summary>
    [Parameter]
    [AllowNull, OfficeLengthTransformation(AllowNull = true)]
    public OfficeLength? MarginTop { get; set; }
    /// <summary>Bottom cell margin.</summary>
    [Parameter]
    [AllowNull, OfficeLengthTransformation(AllowNull = true)]
    public OfficeLength? MarginBottom { get; set; }
    /// <summary>Left cell margin.</summary>
    [Parameter]
    [AllowNull, OfficeLengthTransformation(AllowNull = true)]
    public OfficeLength? MarginLeft { get; set; }
    /// <summary>Right cell margin.</summary>
    [Parameter]
    [AllowNull, OfficeLengthTransformation(AllowNull = true)]
    public OfficeLength? MarginRight { get; set; }
    /// <summary>Cell background color as a color name, hex value or theme role.</summary>
    [Parameter]
    [OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? BackgroundColor { get; set; }
    /// <summary>Shading pattern of the cell background.</summary>
    [Parameter]
    public WordShadingPattern? ShadingPattern { get; set; }
    /// <summary>Cell width.</summary>
    [Parameter]
    [AllowNull, OfficeLengthTransformation(AllowNull = true)]
    public OfficeLength? Width { get; set; }
    /// <summary>Direction of the text in the cell.</summary>
    [Parameter]
    public WordTextDirection? TextDirection { get; set; }
    /// <summary>Keep the cell text on one line; -NoWrap:$false turns wrapping back on.</summary>
    [Parameter]
    public SwitchParameter NoWrap { get; set; }
    /// <summary>Shrink the text to fit the cell width.</summary>
    [Parameter]
    public SwitchParameter FitText { get; set; }
    /// <summary>Number of columns the cell spans, counting itself; following cells in the row merge into it.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? ColumnSpan { get; set; }
    /// <summary>Number of rows the cell spans, counting itself; the cells below merge into it.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? RowSpan { get; set; }
    /// <summary>Undo a horizontal merge: restore the columns of this cell and this many following cells. No new cells are created.</summary>
    [Parameter]
    public int? SplitHorizontal { get; set; }
    /// <summary>Undo a vertical merge: restore the rows of this cell and the cells at the same position in this many following rows. No new cells are created.</summary>
    [Parameter]
    public int? SplitVertical { get; set; }
    /// <summary>Keep the paragraphs of the merged cells in the remaining cell.</summary>
    [Parameter]
    public SwitchParameter CopyParagraphs { get; set; }
    /// <summary>Return the edited cell.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }
    /// <summary>Cell width as a percentage of the table width; can't be combined with -Width.</summary>
    [Parameter]
    public double? WidthPercent { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Width)) && MyInvocation.BoundParameters.ContainsKey(nameof(WidthPercent)))
            throw new PSArgumentException("Use Width or WidthPercent, not both.", nameof(WidthPercent));
        var context = WordDslContext.Current;
        WordTableCell cell = Cell ?? ResolveCell(Table ?? context?.ResolveCurrentTable()
            ?? throw new PSInvalidOperationException("Use WordTableCell inside WordTable, or pass -Table or -Cell."));
        Apply(cell);
        if (Content != null) {
            using (context?.Push(cell))
            using (OfficeDocumentContext.Push(cell)) {
                Content.InvokeReturnAsIs();
            }
        }
        if (PassThru) WriteObject(cell);
    }

    private WordTableCell ResolveCell(WordTable table) {
        if (Row > table.RowCount)
            throw new PSArgumentOutOfRangeException(nameof(Row), Row, $"Table contains {table.RowCount} rows.");
        var row = table.Rows[Row - 1];
        if (Column > row.CellCount)
            throw new PSArgumentOutOfRangeException(nameof(Column), Column, $"Row {Row} contains {row.CellCount} cells.");
        return row.Cells[Column - 1];
    }

    private void Apply(WordTableCell Cell) {
        ValidateMargin(MarginTop, nameof(MarginTop)); ValidateMargin(MarginBottom, nameof(MarginBottom));
        ValidateMargin(MarginLeft, nameof(MarginLeft)); ValidateMargin(MarginRight, nameof(MarginRight));
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Text))) Cell.AddParagraph(Text ?? string.Empty, removeExistingParagraphs: true);
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MarginTop))) Cell.PaddingTop = MarginTop;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MarginBottom))) Cell.PaddingBottom = MarginBottom;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MarginLeft))) Cell.PaddingLeft = MarginLeft;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(MarginRight))) Cell.PaddingRight = MarginRight;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(BackgroundColor))) Cell.FillColor = BackgroundColor;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(ShadingPattern))) Cell.ShadingPattern = ShadingPattern;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Width))) Cell.Width = Width.HasValue ? WordTableWidth.Length(Width.Value) : null;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(WidthPercent))) Cell.Width = WidthPercent.HasValue ? WordTableWidth.Percent(WidthPercent.Value) : null;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(TextDirection))) Cell.TextDirection = TextDirection;
        if (BoundSwitch(nameof(NoWrap)) is bool noWrap) Cell.WrapText = !noWrap;
        if (BoundSwitch(nameof(FitText)) is bool fit) Cell.FitText = fit;
        if (ColumnSpan > 1) Cell.MergeHorizontally(ColumnSpan.Value - 1, CopyParagraphs);
        if (RowSpan > 1) Cell.MergeVertically(RowSpan.Value - 1, CopyParagraphs);
        if (SplitHorizontal.HasValue) Cell.SplitHorizontally(SplitHorizontal.Value);
        if (SplitVertical.HasValue) Cell.SplitVertically(SplitVertical.Value);
    }
    private static void ValidateMargin(OfficeLength? value, string name) {
        if (value.HasValue && (value.Value < OfficeLength.Zero || value.Value.ToTwips() > short.MaxValue))
            throw new PSArgumentOutOfRangeException(name, value, "Cell margins must fit non-negative signed 16-bit twips.");
    }
}
