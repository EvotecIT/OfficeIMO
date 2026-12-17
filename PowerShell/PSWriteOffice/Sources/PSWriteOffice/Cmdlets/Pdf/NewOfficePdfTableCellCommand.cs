using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;
using PSWriteOffice.Services.Table;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Creates a native PDF cell containing text, images or form fields.</summary>
/// <example>
///   <summary>Span a cell across columns</summary>
///   <code>New-OfficePdf -Path .\Totals.pdf {
///     PdfTable -InputObject @(
///         @('Region', 'Q3 (USD m)'),
///         @('North', '1.71'),
///         @(New-OfficePdfTableCell 'Total 1.71' -ColumnSpan 2 -Bold -Alignment Right)
///     )
/// }</code>
///   <para>Creates a cell that spans two columns of an explicit table row.</para>
/// </example>
/// <example>
///   <summary>Build a sign-off table with form fields</summary>
///   <code>$controls = 'Backups tested', 'Access reviewed', 'Patching current'
/// New-OfficePdf -Path .\Audit\Q4-Controls.pdf {
///     PdfHeading 'Q4 control sign-off'
///     $rows = @(, @('Control', 'Done', 'Reviewer'))
///     foreach ($control in $controls) {
///         $id = $control -replace '\W', ''
///         $done = New-OfficePdfTableCell { PdfFormField "$id-Done" -Type CheckBox }
///         $reviewer = New-OfficePdfTableCell { PdfFormField "$id-Reviewer" -Type Choice -Option 'Unassigned', 'Ada', 'Grace' -Value 'Unassigned' }
///         $rows += , @($control, $done, $reviewer)
///     }
///     PdfTable -InputObject $rows
/// }</code>
///   <para>Places check boxes and a reviewer choice field inside table cells so approvers can complete the sheet in any PDF reader.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficePdfTableCell", DefaultParameterSetName = "Text")]
[OutputType(typeof(OfficeTableCellSpec))]
public sealed class NewOfficePdfTableCellCommand : OfficeCmdlet {
    /// <summary>Text for this content.</summary>
    [Parameter(ParameterSetName = "Text", Position = 0)]
    public string? Text { get; set; }
    /// <summary>ColumnSpan for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public int ColumnSpan { get; set; } = 1;
    /// <summary>RowSpan for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public int RowSpan { get; set; } = 1;
    /// <summary>Color for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }
    /// <summary>BackgroundColor for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? BackgroundColor { get; set; }
    /// <summary>Size for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeLengthTransformation]
    public OfficeLength? Size { get; set; }
    /// <summary>Bold for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Bold { get; set; }
    /// <summary>Italic for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Italic { get; set; }
    /// <summary>Underline for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public OfficeTextDecorationStyle? Underline { get; set; }
    /// <summary>Strikethrough for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Strikethrough { get; set; }
    /// <summary>Alignment for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>VerticalAlignment for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public OfficeTextVerticalAlignment? VerticalAlignment { get; set; }
    /// <summary>Link for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public string? Link { get; set; }
    /// <summary>LinkBookmark for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public string? LinkBookmark { get; set; }
    /// <summary>LinkContents for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public string? LinkContents { get; set; }
    /// <summary>Bookmark for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public string? Bookmark { get; set; }
    /// <summary>NoWrap for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public SwitchParameter NoWrap { get; set; }
    /// <summary>Content for this content.</summary>
    [Parameter(ParameterSetName = "Content", Mandatory = true, Position = 0)]
    public ScriptBlock? Content { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var content = new PdfCellContent();
        if (Content != null) {
            using (OfficeDocumentContext.Push(content))
            using (OfficeDocumentContext.Push(content.Runs)) Content.InvokeReturnAsIs();
        } else content.Runs.Add(new PdfTextRun(Text ?? string.Empty, bold: Bold, italic: Italic,
            strikethrough: Strikethrough, color: Color, fontSize: Size, underlineStyle: Underline ?? OfficeTextDecorationStyle.None));
        foreach (var run in content.Runs) {
            if (run.Color == null && Color.HasValue) run.Color(Color.Value);
            if (run.FontSize == null && Size.HasValue) run.FontSize(Size.Value);
        }
        var cell = PdfTableCell.RichTextCell(content.Runs, Link, LinkContents, LinkBookmark, Bookmark,
            ColumnSpan, RowSpan, content.CheckBoxes, content.Fields, content.Images).WithNoWrap(NoWrap);
        var style = new OfficeTableCellStyle { FillColor = BackgroundColor?.ToString(), Align = Alignment?.ToString(), VerticalAlign = VerticalAlignment?.ToString() };
        WriteObject(new OfficeTableCellSpec(cell.Text, ColumnSpan, RowSpan, style.HasAnyValue ? style : null, runs: null, nativeCell: cell));
    }
}
