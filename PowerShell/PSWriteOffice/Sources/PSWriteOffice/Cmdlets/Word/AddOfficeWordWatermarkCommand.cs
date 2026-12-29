using OfficeIMO;
using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Adds a watermark to the current section or header.</summary>
/// <para>Supports text or image watermarks using OfficeIMO.Word. A section watermark goes into the page headers of the section and shows on all its pages. Set up different first or even pages before adding it.</para>
/// <example>
///   <summary>Add a confidentiality watermark while composing a document.</summary>
///   <code>New-OfficeWord -Path .\ProtectedReport.docx {
///     Add-OfficeWordParagraph -Text 'Confidential report'
///     Add-OfficeWordWatermark -Text 'CONFIDENTIAL' -Scale 1.2
///     Protect-OfficeDocument -Restriction ReadOnly -RestrictionPassword 'secret'
/// }</code>
///   <para>Applies a text watermark to the current section and then protects the document through OfficeIMO settings.</para>
/// </example>
/// <example>
///   <summary>Add an image watermark.</summary>
///   <code>New-OfficeWord -Path .\DraftReport.docx {
///     Add-OfficeWordParagraph -Text 'Draft report'
///     Add-OfficeWordWatermark -ImagePath .\Assets\Draft.png -Scale 0.6 -Left 20 -Top 40
/// }</code>
///   <para>Uses the image watermark path and placement parameters exposed by OfficeIMO.Word.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeWordWatermark", DefaultParameterSetName = ParameterSetText)]
[OutputType(typeof(WordWatermark))]
[Alias("WordWatermark") ]
public sealed class AddOfficeWordWatermarkCommand : PSCmdlet
{
    private const string ParameterSetText = "Text";
    private const string ParameterSetImage = "Image";

    /// <summary>Watermark text.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = ParameterSetText)]
    public string Text { get; set; } = string.Empty;

    /// <summary>Path to an image watermark, resolved literally against the current PowerShell location.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = ParameterSetImage)]
    public string ImagePath { get; set; } = string.Empty;

    /// <summary>Horizontal offset for the watermark.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Left { get; set; }

    /// <summary>Vertical offset for the watermark.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Top { get; set; }

    /// <summary>Clockwise rotation in degrees; omission keeps the default diagonal.</summary>
    [Parameter]
    public double? Rotation { get; set; }
    /// <summary>Scale factor for the watermark.</summary>
    [Parameter]
    public double Scale { get; set; } = 1.0;

    /// <summary>Emit the created watermark.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var context = WordDslContext.Require(this);
        var section = context.RequireSection();
        var header = context.CurrentHeader;

        var options = new WordWatermarkOptions
        {
            HorizontalOffset = Left,
            VerticalOffset = Top,
            Rotation = Rotation,
            Scale = Scale
        };
        if (ParameterSetName == ParameterSetImage)
        {
            options.ImagePath = OfficePath.ResolveInput(SessionState, ImagePath, literal: true)[0];
        }
        else
        {
            options.Text = Text;
        }

        WordWatermark watermark = header != null ? header.AddWatermark(options) : section.AddWatermark(options);

        if (PassThru.IsPresent)
        {
            WriteObject(watermark);
        }
    }
}
