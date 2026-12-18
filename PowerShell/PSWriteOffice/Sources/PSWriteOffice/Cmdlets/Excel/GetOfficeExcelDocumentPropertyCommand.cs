using System.Collections;
using System.Globalization;
using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Models;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Gets built-in, application and custom document properties.</summary>
/// <example>
/// <summary>Show document properties</summary>
/// <code>Get-OfficeExcelDocumentProperty -Path .\Reports\Q3-Sales.xlsx</code>
/// <para>Lists the built-in, application and custom properties of a workbook.</para>
/// </example>
/// <example>
/// <summary>Report owners of shared workbooks</summary>
/// <code>Get-ChildItem -Path \\files\Reports -Filter *.xlsx |
///     Get-OfficeExcelDocumentProperty -Name Owner, Classification -Kind Custom |
///     Format-Table</code>
/// <para>Reads the custom Owner and Classification properties of every workbook on the share.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeExcelDocumentProperty", DefaultParameterSetName = "Document")]
[OutputType(typeof(OfficeDocumentPropertyInfo))]
public sealed class GetOfficeExcelDocumentPropertyCommand : PSCmdlet {
    /// <summary>Workbook paths resolved with filesystem wildcard support.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Property name filter (wildcards supported).</summary>
    [Parameter()]
    public string[]? Name { get; set; }

    /// <summary>Property families to return; all of them by default.</summary>
    [Parameter()]
    public OfficeDocumentPropertyKind[]? Kind { get; set; }

    /// <summary>Literal workbook paths, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Caller-owned workbook; omission uses the enclosing Excel content block.</summary>
    [Parameter(ParameterSetName = "Document", ValueFromPipeline = true)]
    public ExcelDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (var scope in ExcelCommandTargets.Workbooks(this, ParameterSetName, Path, LiteralPath, Document, readOnly: true)) {
            var application = new Dictionary<string, object?> {
                ["Company"] = scope.Document.ApplicationProperties.Company,
                ["Manager"] = scope.Document.ApplicationProperties.Manager,
                ["ApplicationName"] = scope.Document.ApplicationProperties.ApplicationName
            };
            WriteObject(OfficeDocumentPropertyCmdlet.Describe(scope.Document.Properties, application, scope.Document.CustomProperties, Kind, Name), true);
        }
    }

}
