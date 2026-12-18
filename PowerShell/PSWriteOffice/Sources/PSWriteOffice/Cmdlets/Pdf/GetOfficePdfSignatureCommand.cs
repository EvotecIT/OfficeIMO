using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Reports signature fields, byte ranges, DocMDP, DSS/LTV evidence and preservation markers.</summary>
/// <example>
///   <summary>Inspect signatures</summary>
///   <code>Get-OfficePdfSignature -Path .\Contracts\MSA-Contoso-Signed.pdf</code>
///   <para>Reports the signature fields, byte ranges and validation findings of a signed PDF.</para>
/// </example>
/// <example>
///   <summary>Audit signed contracts</summary>
///   <code>Get-ChildItem -Path .\Contracts -Filter '*-Signed.pdf' | ForEach-Object {
///     $report = Get-OfficePdfSignature -LiteralPath $_.FullName
///     if ($report.Findings) {
///         [pscustomobject]@{ File = $_.Name; Findings = $report.Findings.Count }
///     }
/// }</code>
///   <para>Checks every signed contract in a folder and lists the files that have findings to follow up.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficePdfSignature", DefaultParameterSetName = "Path")]
[OutputType(typeof(PdfSignatureValidationReport))]
public sealed class GetOfficePdfSignatureCommand : PSCmdlet {
    /// <summary>PDF paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Source password as a SecureString, credential, or warned plaintext value.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }
    /// <summary>After authentication, explicitly ignore owner-imposed usage restrictions.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter IgnorePermissionRestrictions { get; set; }
    /// <summary>Native source parsing, authentication and resource settings.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficeOptionsTransformation(typeof(PdfLoadOptions))]
    public PdfLoadOptions? LoadOptions { get; set; }
    /// <summary>Literal PDF paths, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>Live PDF document.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public PdfDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => PdfInspectionSource.Visit(this, ParameterSetName, Path, LiteralPath, Document, LoadOptions, Password, IgnorePermissionRestrictions, Inspect);

    private void Inspect(PdfDocument document) {
        WriteObject(document.Security.ValidateSignatures());
    }
}
