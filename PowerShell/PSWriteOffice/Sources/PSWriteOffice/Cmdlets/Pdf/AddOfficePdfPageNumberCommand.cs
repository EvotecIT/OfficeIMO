using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Inserts a live page number (optionally 'of total') inside Set-OfficePdfHeader or PdfFooter.</summary>
/// <example><summary>Number the pages.</summary><code>New-OfficePdf -Path .\Numbered.pdf {
///     Set-OfficePdfFooter {
///         PdfText 'Page '
///         PdfPageNumber -IncludeTotal
///     }
///     PdfParagraph 'Body text.'
/// }</code></example>
/// <example>
///   <summary>Style the number in a branded footer.</summary>
///   <code>New-OfficePdf -Path .\Reports\Pricing-2027.pdf {
///     Set-OfficePdfFooter -Alignment Right {
///         PdfText 'Confidential - Northwind Traders - ' -Color TextMuted
///         PdfPageNumber -IncludeTotal -Separator ' / ' -Bold
///     }
///     PdfHeading 'Pricing 2027'
/// }</code>
///   <para>Combines a confidentiality label with a bold page number and a slash separator, aligned right.</para>
/// </example>
[Cmdlet("Add", "OfficePdfPageNumber", DefaultParameterSetName = "Context")]
[OutputType(typeof(void))]
[Alias("PdfPageNumber") ]
public sealed class AddOfficePdfPageNumberCommand : OfficeCmdlet {
    /// <summary>Add the total page count after the page number, as in 3 / 10.</summary>
    [Parameter(ParameterSetName = "Context")]
    public SwitchParameter IncludeTotal { get; set; }
    /// <summary>Text between the page number and the total; / by default.</summary>
    [Parameter(ParameterSetName = "Context")]
    public string? Separator { get; set; }
    /// <summary>Make the text bold.</summary>
    [Parameter(ParameterSetName = "Context")]
    public SwitchParameter Bold { get; set; }
    /// <summary>Make the text italic.</summary>
    [Parameter(ParameterSetName = "Context")]
    public SwitchParameter Italic { get; set; }
    /// <summary>Strike through the text.</summary>
    [Parameter(ParameterSetName = "Context")]
    public SwitchParameter Strikethrough { get; set; }
    /// <summary>Shared underline style; bare -Underline means Single.</summary>
    [Parameter(ParameterSetName = "Context")]
    public OfficeTextDecorationStyle? Underline { get; set; }
    /// <summary>Text color as a color name, hex value or theme role.</summary>
    [Parameter(ParameterSetName = "Context")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }
    /// <summary>Background color as a color name, hex value or theme role.</summary>
    [Parameter(ParameterSetName = "Context")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? BackgroundColor { get; set; }
    /// <summary>Font family name or standard PDF font; completes from the theme and registered fonts.</summary>
    [Parameter(ParameterSetName = "Context")]
    public string? Font { get; set; }
    /// <summary>Font size; numbers are points and explicit units such as 12pt are accepted.</summary>
    [Parameter(ParameterSetName = "Context")]
    [OfficeLengthTransformation]
    public OfficeLength? Size { get; set; }
    /// <summary>Superscript or subscript positioning.</summary>
    [Parameter(ParameterSetName = "Context")]
    public OfficeTextBaseline? Baseline { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var running = OfficeDocumentContext.Find<PdfRunningTextContent>() ?? throw new PSInvalidOperationException("Use PdfPageNumber inside Set-OfficePdfHeader or Set-OfficePdfFooter content.");
        PdfStandardFont? standard = null;
        string? family = Font;
        if (Font != null && Enum.TryParse(Font, true, out PdfStandardFont parsed)) { standard = parsed; family = null; }
        var style = new PdfTextRun(string.Empty, bold: Bold, italic: Italic, strikethrough: Strikethrough,
            color: Color, backgroundColor: BackgroundColor, fontSize: Size, fontFamily: family, standardFont: standard,
            baseline: Baseline ?? OfficeTextBaseline.Normal, underlineStyle: Underline ?? OfficeTextDecorationStyle.None);
        running.CurrentPage(style);
        if (IncludeTotal) { running.Run(new PdfTextRun(Separator ?? "/")); running.TotalPages(style); }
    }
}
