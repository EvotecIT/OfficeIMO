using System.Management.Automation;
using OfficeIMO.Pdf;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds an embedded file attachment to a generated PDF document.</summary>
/// <example>
///   <summary>Embed source data in a generated PDF.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$dataPath = '.\Examples\Documents\ServiceData.json'
/// Set-Content -Path $dataPath -Value '{ "service": "Directory", "status": "Healthy" }'
/// New-OfficePdf -Path .\Examples\Documents\PdfWithAttachment.pdf {
///     Add-OfficePdfHeading -Text 'Service report'
///     Add-OfficePdfAttachment -Path $dataPath -Name 'service-data.json' -MimeType 'application/json' -Description 'Source data used by the report.'
/// }</code>
///   <para>Embeds a supporting JSON file in the generated PDF.</para>
/// </example>
/// <example>
///   <summary>Ship the source data with a report.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$sales = @(
///     [pscustomobject]@{ Region = 'North'; Q1 = 1.42; Q2 = 1.55; Q3 = 1.71 }
///     [pscustomobject]@{ Region = 'South'; Q1 = 0.98; Q2 = 1.04; Q3 = 1.12 }
///     [pscustomobject]@{ Region = 'East'; Q1 = 1.21; Q2 = 1.18; Q3 = 1.36 }
///     [pscustomobject]@{ Region = 'West'; Q1 = 1.65; Q2 = 1.79; Q3 = 1.88 }
/// )
/// $dataPath = '.\Reports\Q3-Sales.json'
/// $sales | ConvertTo-Json | Set-Content -Path $dataPath
/// New-OfficePdf -Path .\Reports\Q3-Sales.pdf {
///     PdfHeading 'Q3 sales'
///     PdfTable -InputObject $sales
///     PdfAttachment $dataPath -Name 'q3-sales.json' -MimeType 'application/json' -Relationship Source -Description 'Data used for the tables in this report.'
/// }</code>
///   <para>Exports the data behind a report to JSON and embeds it as the source file, so readers can audit the numbers.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePdfAttachment", DefaultParameterSetName = ParameterSetContext)]
[OutputType(typeof(PdfDocument))]
[Alias("PdfAttachment") ]
public sealed class AddOfficePdfAttachmentCommand : PSCmdlet
{
    private const string ParameterSetContext = "Context";
    private const string ParameterSetDocument = "Document";

    /// <summary>PDF document to update outside the DSL context.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = ParameterSetDocument)]
    public PdfDocument Document { get; set; } = null!;

    /// <summary>File path to embed in the generated PDF.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Path { get; set; } = string.Empty;

    /// <summary>Optional embedded file name. The source file name is used when omitted.</summary>
    [Parameter]
    public string? Name { get; set; }

    /// <summary>Optional MIME type for the embedded file.</summary>
    [Parameter]
    public string? MimeType { get; set; }

    /// <summary>Associated-file relationship between the PDF and the embedded file.</summary>
    [Parameter]
    public PdfAssociatedFileRelationship Relationship { get; set; } = PdfAssociatedFileRelationship.Supplement;

    /// <summary>Optional human-readable attachment description.</summary>
    [Parameter]
    public string? Description { get; set; }

    /// <summary>Accepted for compatibility. The replacement document is always emitted when -Document is used.</summary>
    [Parameter(ParameterSetName = ParameterSetDocument)]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var inputPath = PdfCommandUtilities.ResolvePath(this, Path);
        var fileName = string.IsNullOrWhiteSpace(Name)
            ? System.IO.Path.GetFileName(inputPath)
            : Name!;
        var attachment = new PdfEmbeddedFile(fileName, File.ReadAllBytes(inputPath), MimeType, Relationship, Description);

        if (ParameterSetName == ParameterSetDocument)
        {
            var document = Document ?? throw new PSArgumentNullException(nameof(Document));
            document.Attachments.Add(attachment);
            WriteObject(document);
            return;
        }

        PdfCommandUtilities.ConfigureOptions(this, options => options.AddEmbeddedFile(attachment));
    }
}
