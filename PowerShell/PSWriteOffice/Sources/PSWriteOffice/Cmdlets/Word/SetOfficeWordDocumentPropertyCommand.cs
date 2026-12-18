using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Sets built-in, application and custom document properties on a Word document.</summary>
/// <para>Only the parameters you supply change the document. Custom properties come from a hashtable; a $null value removes one.</para>
/// <example>
///   <summary>Set built-in and custom release metadata.</summary>
///   <code>New-OfficeWord -Path .\QuarterlyReport.docx {
///     Set-OfficeWordDocumentProperty -Title 'Quarterly Report' -Author 'Finance' -CustomProperty @{ ReleaseStatus = 'Approved' }
///     Add-OfficeWordParagraph -Text 'Approved quarterly report'
/// }
/// Get-OfficeWordDocumentProperty -Path .\QuarterlyReport.docx -Name Title, ReleaseStatus</code>
///   <para>Writes document metadata during composition and reads it back for proof.</para>
/// </example>
/// <example>
///   <summary>Stamp release metadata on a set of reports.</summary>
///   <code>Get-ChildItem -Path .\Reports\Q3 -Filter *.docx | Open-OfficeWord {
///     Set-OfficeWordDocumentProperty -Subject 'Q3 2026 reporting' -CustomProperty @{
///         ReleaseStatus = 'Approved'
///         ReviewedOn    = Get-Date
///     }
/// }</code>
///   <para>Sets built-in and custom properties on each report so a document library can filter them.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeWordDocumentProperty")]
[OutputType(typeof(WordDocument))]
public sealed class SetOfficeWordDocumentPropertyCommand : OfficeDocumentPropertyCmdlet {
    /// <summary>Live document; omission uses the enclosing Word content block.</summary>
    [Parameter(ValueFromPipeline = true)]
    [ValidateNotNull]
    public WordDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = Document ?? WordDslContext.Require(this).Document;
        Apply(document.Properties, value => document.ApplicationProperties.Company = value,
            value => document.ApplicationProperties.Manager = value, document.CustomProperties);
        if (PassThru.IsPresent) WriteObject(document);
    }
}
