using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds a page break to a PDF document.</summary>
/// <example>
///   <summary>Start an appendix on a new page.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficePdf -Path .\Examples\Documents\PdfPageBreak.pdf {
///     Add-OfficePdfHeading -Text 'Service review'
///     Add-OfficePdfParagraph -Text 'Summary content stays on the first page.'
///     Add-OfficePdfPageBreak
///     Add-OfficePdfHeading -Text 'Appendix' -Level 2
/// }</code>
///   <para>Forces the appendix section to begin on the next page.</para>
/// </example>
/// <example>
///   <summary>Give each region its own page.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$sales = @(
///     [pscustomobject]@{ Region = 'North'; Q1 = 1.42; Q2 = 1.55; Q3 = 1.71 }
///     [pscustomobject]@{ Region = 'South'; Q1 = 0.98; Q2 = 1.04; Q3 = 1.12 }
///     [pscustomobject]@{ Region = 'East'; Q1 = 1.21; Q2 = 1.18; Q3 = 1.36 }
///     [pscustomobject]@{ Region = 'West'; Q1 = 1.65; Q2 = 1.79; Q3 = 1.88 }
/// )
/// New-OfficePdf -Path .\Reports\Regional-Sales.pdf {
///     for ($i = 0; $i -lt $sales.Count; $i++) {
///         PdfHeading "$($sales[$i].Region) region"
///         PdfTable -InputObject $sales[$i]
///         if ($i -lt $sales.Count - 1) {
///             PdfPageBreak
///         }
///     }
/// }</code>
///   <para>Writes one page per region from data, breaking between regions but not after the last one.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePdfPageBreak", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(PdfDocument))]
[Alias("PdfPageBreak") ]
public sealed class AddOfficePdfPageBreakCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>PDF document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public PdfDocument Document { get; set; } = null!;

    /// <summary>Emit the updated document.</summary>
    [Parameter(ParameterSetName = ParameterSetDocument)]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var document = PdfCommandUtilities.ComposeContent(this, Document, ParameterSetName, ParameterSetDocument,
            content => content.PageBreak());
        if (PassThru.IsPresent && document != null)
        {
            WriteObject(document);
        }
    }
}
