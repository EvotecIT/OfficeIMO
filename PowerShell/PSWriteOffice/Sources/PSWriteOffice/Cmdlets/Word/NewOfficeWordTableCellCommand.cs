using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Table;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Creates a plain or recorded rich Word cell for explicit table rows.</summary>
/// <example>
///   <summary>Define a merged cell</summary>
///   <code>$cell = New-OfficeWordTableCell -Text 'Identity systems' -ColumnSpan 3</code>
///   <para>Creates a cell definition that spans three columns.</para>
/// </example>
/// <example>
///   <summary>Append a total row</summary>
///   <code>$doc = Open-OfficeWord -Path .\Reports\Q3-Sales.docx
/// $table = Get-OfficeWordTable -Document $doc | Select-Object -First 1
/// $total = @(
///     New-OfficeWordTableCell -Text 'Total' -ColumnSpan 2 -Bold
///     New-OfficeWordTableCell -Text '414,100' -Alignment Right -Bold
/// )
/// Add-OfficeWordTableRow -Table $table -InputObject $total
/// Save-OfficeWord -Document $doc
/// Close-OfficeWord -Document $doc</code>
///   <para>Builds a bold total row with a spanned label and a right-aligned amount, then appends it to a table.</para>
/// </example>
/// <example>
///   <summary>Define a cell from styled runs</summary>
///   <code>$status = New-OfficeWordTableCell -BackgroundColor '#FEE2E2' {
///     WordText 'Failed ' -Bold -Color Danger
///     WordText '(retry at 02:00)'
/// }
/// Add-OfficeWordTableRow -Table $table -InputObject 'Nightly backup', $status</code>
///   <para>Records WordText runs in the cell definition, so one cell can mix plain and colored text.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeWordTableCell", DefaultParameterSetName = "Text")]
[OutputType(typeof(OfficeTableCellSpec))]
public sealed class NewOfficeWordTableCellCommand : PSCmdlet {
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
    /// <summary>Cell background color as a color name, hex value or theme role.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? BackgroundColor { get; set; }
    /// <summary>Horizontal alignment.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>Vertical alignment of the content in the cell.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public OfficeTextVerticalAlignment? VerticalAlignment { get; set; }
    /// <summary>Make the text bold.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Bold { get; set; }
    /// <summary>Make the text italic.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Italic { get; set; }
    /// <summary>Strike through the text.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Strikethrough { get; set; }
    /// <summary>Underline style for the text.</summary>
    [Parameter(ParameterSetName = "Text")]
    public OfficeTextDecorationStyle? Underline { get; set; }
    /// <summary>Text color as a color name, hex value or theme role.</summary>
    [Parameter(ParameterSetName = "Text")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }
    /// <summary>Font family name.</summary>
    [Parameter(ParameterSetName = "Text")]
    public string? Font { get; set; }
    /// <summary>Font size; numbers are points and explicit units such as 12pt are accepted.</summary>
    [Parameter(ParameterSetName = "Text")]
    [OfficeLengthTransformation]
    public OfficeLength? Size { get; set; }
    /// <summary>Block of WordText commands whose runs make up the cell text.</summary>
    [Parameter(ParameterSetName = "Content", Mandatory = true, Position = 0)]
    public ScriptBlock? Content { get; set; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var content = new WordCellContent();
        if (Content != null) { using (OfficeDocumentContext.Push(content)) Content.InvokeReturnAsIs(); }
        else {
            string text = Text ?? string.Empty;
            bool bold = Bold, italic = Italic, strike = Strikethrough;
            var underline = Underline; var color = Color; var font = Font; var size = Size;
            content.Text.Add(paragraph => {
                var run = paragraph.AddFormattedText(text, bold, italic, underline);
                run.Strikethrough = strike;
                if (color.HasValue) run.Color = color.Value;
                if (font != null) run.FontFamily = font;
                if (size.HasValue) run.FontSize = size.Value;
            });
        }
        var style = new OfficeTableCellStyle {
            FillColor = BackgroundColor?.ToString(), Align = Alignment?.ToString(), VerticalAlign = VerticalAlignment?.ToString()
        };
        WriteObject(new OfficeTableCellSpec(Text, ColumnSpan, RowSpan, style.HasAnyValue ? style : null, runs: null, nativeCell: content));
    }
}
