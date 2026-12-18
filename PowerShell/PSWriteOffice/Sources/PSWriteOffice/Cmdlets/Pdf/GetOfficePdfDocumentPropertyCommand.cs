using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Gets the document information of a PDF: title, author, subject, keywords and dates.</summary>
/// <example>
///   <summary>Read document properties</summary>
///   <code>Get-OfficePdfDocumentProperty -Path .\Report.pdf</code>
///   <para>Returns the title, author, subject, keywords, creation and modification dates.</para>
/// </example>
/// <example>
///   <summary>Find PDFs without a title</summary>
///   <code>Get-ChildItem -Path .\Archive -Filter *.pdf | ForEach-Object {
///     $properties = Get-OfficePdfDocumentProperty -LiteralPath $_.FullName
///     if (-not $properties.Title) { $_.Name }
/// }</code>
///   <para>Lists the files a screen reader would announce by file name, because they have no title.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficePdfDocumentProperty", DefaultParameterSetName = "Path")]
[OutputType(typeof(PdfDocumentProperties))]
public sealed class GetOfficePdfDocumentPropertyCommand : PSCmdlet {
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
    protected override void ProcessRecord() => PdfInspectionSource.Visit(this, ParameterSetName, Path, LiteralPath, Document, LoadOptions, Password, IgnorePermissionRestrictions,
        document => WriteObject(document.Properties));
}
