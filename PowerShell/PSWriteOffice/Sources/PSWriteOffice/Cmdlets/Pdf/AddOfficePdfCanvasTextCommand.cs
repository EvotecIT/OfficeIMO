using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;
using PSWriteOffice.Services.Table;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds plain or rich native text to the active PDF canvas.</summary>
/// <example>
///   <summary>Write text at a fixed position</summary>
///   <code>Add-OfficePdfStamp -Path .\Report.pdf -OutputPath .\Report-Review.pdf -Content {
///     PdfCanvasText 'Review copy' -Left 1.25cm -Top 1cm -Size 9pt -Color TextMuted
/// }</code>
///   <para>Prints a review label near the bottom-left corner of every page of an existing PDF.</para>
/// </example>
/// <example>
///   <summary>Stamp a styled page label</summary>
///   <code>Add-OfficePdfStamp -Path .\Reports\Q3-Sales.pdf -OutputPath .\Reports\Q3-Sales-Labeled.pdf -Page '1,last' -Content {
///     param($canvas, $page)
///     PdfCanvasText -Left 1.25cm -Top 1cm -Width 12cm {
///         PdfText 'Owner: ' -Bold
///         PdfText 'Sales operations' -Color Accent1
///         PdfText " - page $($page.PageNumber) of $($page.PageCount)"
///     }
/// }</code>
///   <para>Uses the page context from the canvas callback to print an owner label and the page position on the first and last pages.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePdfCanvasText", DefaultParameterSetName = "Text")]
[OutputType(typeof(void))]
[Alias("PdfCanvasText")]
public sealed class AddOfficePdfCanvasTextCommand : OfficeCmdlet {
    /// <summary>Text for this content.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true, Position = 0)]
    public string? Text { get; set; }
    /// <summary>Distance from the left edge of the page to the text box.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true)]
    [Parameter(ParameterSetName = "Content", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength Left { get; set; } = OfficeLength.Zero;
    /// <summary>Distance from the top edge of the page to the text box.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true)]
    [Parameter(ParameterSetName = "Content", Mandatory = true)]
    [OfficeLengthTransformation]
    public OfficeLength Top { get; set; } = OfficeLength.Zero;
    /// <summary>Width for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeLengthTransformation]
    public OfficeLength? Width { get; set; }
    /// <summary>Height for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeLengthTransformation]
    public OfficeLength? Height { get; set; }
    /// <summary>Alignment for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>LineHeight for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeLengthTransformation]
    public OfficeLength? LineHeight { get; set; }
    /// <summary>Bold for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Bold { get; set; }
    /// <summary>Italic for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Italic { get; set; }
    /// <summary>Strikethrough for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public SwitchParameter Strikethrough { get; set; }
    /// <summary>Underline for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public OfficeTextDecorationStyle? Underline { get; set; }
    /// <summary>Color for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }
    /// <summary>BackgroundColor for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? BackgroundColor { get; set; }
    /// <summary>Font for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public string? Font { get; set; }
    /// <summary>Size for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Content")]
    [OfficeLengthTransformation]
    public OfficeLength? Size { get; set; }
    /// <summary>Baseline for this content.</summary>
    [Parameter(ParameterSetName = "Text")]
    public OfficeTextBaseline? Baseline { get; set; }
    /// <summary>Content for this content.</summary>
    [Parameter(ParameterSetName = "Content", Mandatory = true, Position = 0)]
    public ScriptBlock? Content { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var context = PdfCanvasDslContext.Require(this);
        var width = Width ?? OfficeLength.Points(context.Page.Width.ToPoints() - Left.ToPoints());
        var height = Height ?? OfficeLength.Points(context.Page.Height.ToPoints() - Top.ToPoints());
        if (width <= OfficeLength.Zero || height <= OfficeLength.Zero) throw new PSArgumentException("The text frame must have positive dimensions inside the page.");
        var runs = new List<PdfTextRun>();
        if (Content != null) { using (OfficeDocumentContext.Push(runs)) Content.InvokeReturnAsIs(); }
        else {
            PdfStandardFont? standard = null; string? family = Font;
            if (Font != null && Enum.TryParse(Font, true, out PdfStandardFont parsed)) { standard = parsed; family = null; }
            runs.Add(new PdfTextRun(Text ?? string.Empty, bold: Bold, italic: Italic, strikethrough: Strikethrough,
                underlineStyle: Underline ?? OfficeTextDecorationStyle.None, backgroundColor: BackgroundColor,
                standardFont: standard, fontFamily: family, baseline: Baseline ?? OfficeTextBaseline.Normal));
        }
        foreach (var run in runs) if (run.LinkUri != null || run.LinkDestinationName != null)
            throw new PSArgumentException("Canvas text does not support links; use flowing PdfText.");
        context.Canvas.Text(runs, Left, Top, width, height, Color, Alignment ?? OfficeAlignment.Left, Size, LineHeight);
    }
}
