using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;
using OfficeIMO.Rtf;
namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Adds a paragraph to an RTF document.</summary>
/// <example><summary>Use the native OfficeRtfParagraph command.</summary><code>$rtf = New-OfficeRtf
/// Add-OfficeRtfParagraph -Document $rtf -Text 'Maintenance completed.'
/// Save-OfficeRtf -Document $rtf -Path .\Notes\Maintenance.rtf</code></example>
/// <example>
///   <summary>Append a sign-off to an existing letter.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$letter = Open-OfficeRtf -Path .\Letters\Renewal.rtf
/// $letter | Add-OfficeRtfParagraph -Text 'Kind regards,'
/// $letter | Add-OfficeRtfParagraph -Text 'Service Desk' -Bold
/// Save-OfficeRtf -Document $letter</code>
///   <para>Open the letter, add closing lines and save it back.</para>
/// </example>
[Cmdlet("Add", "OfficeRtfParagraph", DefaultParameterSetName = "Context")]
[OutputType(typeof(RtfParagraph))]
[Alias("RtfParagraph") ]
public sealed class AddOfficeRtfParagraphCommand : OfficeCmdlet {
    /// <summary>Text for this operation.</summary>
    [Parameter(ParameterSetName = "Context", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "Document", Mandatory = true, Position = 0)]
    public string? Text { get; set; }
    /// <summary>Bold for this operation.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter Bold { get; set; }
    /// <summary>Italic for this operation.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter Italic { get; set; }
    /// <summary>Native RTF underline variant.</summary>
    [Parameter] public OfficeTextDecorationStyle? Underline { get; set; }
    /// <summary>Apply strikethrough; explicit false clears it.</summary>
    [Parameter] public SwitchParameter Strikethrough { get; set; }
    /// <summary>Font family registered in the document font table.</summary>
    [Parameter, ValidateNotNullOrEmpty] public string? Font { get; set; }
    /// <summary>Font size; a number means points.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength? Size { get; set; }
    /// <summary>Opaque RGB text color, including CSS names and theme roles.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? Color { get; set; }
    /// <summary>Absolute URL the paragraph text links to, written as a native RTF HYPERLINK field.</summary>
    [Parameter, ValidateNotNullOrEmpty] public string? Link { get; set; }
    /// <summary>Bookmark in this document the paragraph text links to, written as a HYPERLINK \l field.</summary>
    [Parameter, ValidateNotNullOrEmpty] public string? LinkBookmark { get; set; }
    /// <summary>Alignment for this operation.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>Return the paragraph this command added.</summary>
    [Parameter(ParameterSetName = "Context")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter PassThru { get; set; }
    /// <summary>Document for this operation.</summary>
    [Parameter(ParameterSetName = "Document", ValueFromPipeline = true)]
    public RtfDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = Document ?? OfficeDocumentContext.Find<RtfDocument>() ?? throw new PSInvalidOperationException("Pass Document or use RtfParagraph inside New-OfficeRtf.");
        if (Size.HasValue && (Size.Value.ToPoints() <= 0 || Size.Value.ToPoints() > int.MaxValue / 2D))
            throw new PSArgumentOutOfRangeException(nameof(Size), Size, "Font size is outside the native RTF range.");
        OfficeColor? color = Color?.Resolve(OfficeTheme.Default);
        if (color.HasValue && color.Value.A != 255) throw new PSArgumentException("RTF text color requires an opaque RGB color.", nameof(Color));
        if (Link != null && LinkBookmark != null) throw new PSArgumentException("Specify either -Link or -LinkBookmark, not both.");
        Uri? link = null;
        if (Link != null && (!Uri.TryCreate(Link, UriKind.Absolute, out link) || link.IsFile))
            throw new PSArgumentException("Link must be an absolute URL. Use -LinkBookmark for a place in this document.", nameof(Link));
        if (LinkBookmark != null && LinkBookmark.IndexOfAny(new[] { '"', '\\' }) >= 0)
            throw new PSArgumentException("A bookmark name cannot contain quotes or backslashes.", nameof(LinkBookmark));
        int? fontId = Font == null ? null : document.AddFont(Font);
        RtfParagraph paragraph;
        IReadOnlyList<RtfRun> runs;
        if (LinkBookmark == null) {
            paragraph = document.AddParagraph(Text!);
            runs = paragraph.Runs;
        } else {
            paragraph = document.AddParagraph();
            RtfField field = paragraph.AddField("HYPERLINK \\l \"" + LinkBookmark + "\"");
            field.GetOrCreateHyperlinkField().SubAddress = LinkBookmark;
            field.Result.AddText(Text!);
            runs = field.Result.Runs;
        }
        if (Alignment.HasValue) paragraph.Alignment = Alignment.Value switch {
            OfficeAlignment.Center => OfficeAlignment.Center,
            OfficeAlignment.Right or OfficeAlignment.End => OfficeAlignment.Right,
            OfficeAlignment.Justify => OfficeAlignment.Justify,
            _ => OfficeAlignment.Left
        };
        foreach (var run in runs) {
            if (BoundSwitch(nameof(Bold)) is bool bold) run.Bold = bold;
            if (BoundSwitch(nameof(Italic)) is bool italic) run.Italic = italic;
            if (BoundSwitch(nameof(Strikethrough)) is bool strike) run.Strikethrough = strike;
            if (Underline.HasValue) run.UnderlineStyle = Underline.Value;
            if (fontId.HasValue) run.FontId = fontId.Value;
            if (Size.HasValue) run.FontSize = Size.Value;
            if (color.HasValue) run.ForegroundColor = color.Value;
            if (link != null) run.Hyperlink = link;
        }
        if (PassThru) WriteObject(paragraph);
    }
}
