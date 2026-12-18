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
    /// <summary>Cell text.</summary>
    [Parameter(ParameterSetName = "Text", Position = 0)]
    public string? Text { get; set; }
    /// <summary>Number of columns the cell spans; 1 by default.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public int ColumnSpan { get; set; } = 1;
    /// <summary>Number of rows the cell spans; 1 by default.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public int RowSpan { get; set; } = 1;
    /// <summary>Text color as a color name, hex value or theme role.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }
    /// <summary>Cell background color as a color name, hex value or theme role.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? BackgroundColor { get; set; }
    /// <summary>Font size; numbers are points and explicit units such as 12pt are accepted.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeLengthTransformation]
    public OfficeLength? Size { get; set; }
    /// <summary>Make the text bold.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Bold { get; set; }
    /// <summary>Make the text italic.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Italic { get; set; }
    /// <summary>Underline style for the text.</summary>
    [Parameter(ParameterSetName = "Text")]
    public OfficeTextDecorationStyle? Underline { get; set; }
    /// <summary>Strike through the text.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Strikethrough { get; set; }
    /// <summary>Horizontal alignment.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>Vertical alignment of the content in the cell.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public OfficeTextVerticalAlignment? VerticalAlignment { get; set; }
    /// <summary>URL the cell links to.</summary>
    [Parameter(ParameterSetName = "Text")]
    public string? Link { get; set; }
    /// <summary>Named destination in the document the cell links to.</summary>
    [Parameter(ParameterSetName = "Text")]
    public string? LinkBookmark { get; set; }
    /// <summary>Description of the link for assistive technology.</summary>
    [Parameter(ParameterSetName = "Text")]
    public string? LinkContents { get; set; }
    /// <summary>Named destination created at the cell, for links elsewhere in the document.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public string? Bookmark { get; set; }
    /// <summary>Keep the cell text on one line.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public SwitchParameter NoWrap { get; set; }
    /// <summary>Block of text-run and form commands that make up the cell.</summary>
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
