using PSWriteOffice.Foundation;
using PSWriteOffice.Models;
using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets built-in, application and custom document properties.</summary>
/// <example>
///   <summary>Read document properties</summary>
///   <code>Get-OfficeWordDocumentProperty -Path .\Reports\Q3-Status.docx</code>
///   <para>Returns the built-in, application and custom properties of the document.</para>
/// </example>
/// <example>
///   <summary>Report release status across a library</summary>
///   <code>foreach ($file in Get-ChildItem -Path .\Reports\Q3 -Filter *.docx) {
///     $status = Get-OfficeWordDocumentProperty -LiteralPath $file.FullName -Name ReleaseStatus -Kind Custom
///     if ($status.Value -ne 'Approved') {
///         [pscustomobject]@{ Report = $file.Name; Status = $status.Value }
///     }
/// }</code>
///   <para>Reads the custom ReleaseStatus property of every report to find the ones not yet approved.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordDocumentProperty", DefaultParameterSetName = "Document")]
[OutputType(typeof(OfficeDocumentPropertyInfo))]
public sealed class GetOfficeWordDocumentPropertyCommand : PSCmdlet {
    /// <summary>Word document paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Property name filter; wildcards are supported.</summary>
    [Parameter]
    public string[]? Name { get; set; }
    /// <summary>Property families to return; all of them by default.</summary>
    [Parameter]
    public OfficeDocumentPropertyKind[]? Kind { get; set; }
    /// <summary>Literal Word document paths, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>Live document; omission uses the enclosing Word content block.</summary>
    [Parameter(ParameterSetName = "Document", ValueFromPipeline = true)]
    public WordDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, Inspect);
    }

    private void Inspect(WordDocument document) {
        var application = new Dictionary<string, object?> {
            ["Company"] = document.ApplicationProperties.Company,
            ["Manager"] = document.ApplicationProperties.Manager,
            ["ApplicationName"] = document.ApplicationProperties.Application
        };
        WriteObject(OfficeDocumentPropertyCmdlet.Describe(document.Properties, application, document.CustomProperties, Kind, Name), true);
    }
}
