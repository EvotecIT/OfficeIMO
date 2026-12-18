using System.Management.Automation;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Sets built-in, application and custom document properties on an Excel workbook.</summary>
/// <para>Only the parameters you supply change the workbook. Custom properties come from a hashtable; a $null value removes one.</para>
/// <example>
/// <summary>Set the document title</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Q3-Sales.xlsx {
///     Set-OfficeExcelDocumentProperty -Title 'Q3 sales' -Company 'Contoso'
/// }</code>
/// <para>Sets the built-in Title and the Company application property.</para>
/// </example>
/// <example>
/// <summary>Tag a workbook with custom metadata</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Q3-Sales.xlsx {
///     Set-OfficeExcelDocumentProperty -CustomProperty @{
///         Owner          = 'Sales Operations'
///         Classification = 'Internal'
///         ReviewDate     = (Get-Date).AddMonths(6)
///     }
/// }</code>
/// <para>Adds owner, classification and review-date custom properties that document management can search.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeExcelDocumentProperty")]
[OutputType(typeof(ExcelDocument))]
public sealed class SetOfficeExcelDocumentPropertyCommand : OfficeDocumentPropertyCmdlet {
    /// <summary>Live workbook; omission uses the enclosing Excel content block.</summary>
    [Parameter(ValueFromPipeline = true)]
    [ValidateNotNull]
    public ExcelDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var document = Document ?? ExcelDslContext.Require(this).Document;
        Apply(document.Properties, value => document.ApplicationProperties.Company = value,
            value => document.ApplicationProperties.Manager = value, document.CustomProperties);
        if (PassThru.IsPresent) WriteObject(document);
    }
}
