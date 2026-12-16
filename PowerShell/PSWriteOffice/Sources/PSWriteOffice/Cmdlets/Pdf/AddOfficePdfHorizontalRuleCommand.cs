using PSWriteOffice.Foundation;
using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds a horizontal rule divider to a generated PDF document.</summary>
/// <example>
///   <summary>Separate report sections with a divider.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePdf -Path .\Examples\Documents\PdfDivider.pdf {
///     Add-OfficePdfHeading -Text 'Executive summary'
///     Add-OfficePdfParagraph -Text 'The service is healthy.'
///     Add-OfficePdfHorizontalRule -StrokeColor '#CBD5E1' -StrokeWidth 0.75 -SpacingBefore 10 -SpacingAfter 10
///     Add-OfficePdfHeading -Text 'Signals' -Level 2
///   }</code>
///   <para>Adds a visual divider between generated PDF sections.</para>
/// </example>
/// <example>
///   <summary>Separate a signature block.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePdf -Path .\Reports\Change-Approval.pdf {
///     PdfHeading 'Change approval'
///     PdfParagraph 'The change board approved CHG0042 for the 8 November window.'
///     PdfHorizontalRule -StrokeWidth 1.5pt -StrokeColor Accent1 -SpacingBefore 24pt -SpacingAfter 6pt
///     PdfParagraph 'Approved by: Change advisory board'
/// }</code>
///   <para>Adds a thicker rule with extra space above it to set off the approval area at the end of a report.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePdfHorizontalRule", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(PdfDocument))]
[Alias("PdfHorizontalRule") ]
public sealed class AddOfficePdfHorizontalRuleCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>PDF document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public PdfDocument Document { get; set; } = null!;

    /// <summary>Rule line width; a number means points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? StrokeWidth { get; set; }

    /// <summary>Rule line color. Named colors and hexadecimal values are accepted.</summary>
    [Parameter]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? StrokeColor { get; set; }

    /// <summary>Spacing before the rule in PDF points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? SpacingBefore { get; set; }

    /// <summary>Spacing after the rule in PDF points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? SpacingAfter { get; set; }

    /// <summary>Emit the updated document.</summary>
    [Parameter(ParameterSetName = ParameterSetDocument)]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var document = PdfCommandUtilities.ComposeContent(this, Document, ParameterSetName, ParameterSetDocument,
            content => content.HorizontalRule(StrokeWidth, StrokeColor, SpacingBefore, SpacingAfter));
        if (PassThru.IsPresent && document != null)
        {
            WriteObject(document);
        }
    }
}
