using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Lists fonts with embedding and ToUnicode diagnostics.</summary>
/// <example>
///   <summary>List fonts</summary>
///   <code>Get-OfficePdfFont -Path .\Report.pdf</code>
///   <para>Shows each font with its embedding and ToUnicode status.</para>
/// </example>
/// <example>
///   <summary>Find PDFs whose text may not extract</summary>
///   <code>Get-ChildItem -Path .\Archive -Filter '*.pdf' | ForEach-Object {
///     $file = $_
///     Get-OfficePdfFont -LiteralPath $file.FullName -NeedsReview |
///         Select-Object @{ Name = 'File'; Expression = { $file.Name } }, BaseFont, HasToUnicodeMap, HasEmbeddedFontFile
/// }</code>
///   <para>Checks a folder for fonts that need review, such as missing ToUnicode maps, before indexing the files for search.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficePdfFont", DefaultParameterSetName = "Path")]
[OutputType(typeof(PdfFontDiagnostic))]
public sealed class GetOfficePdfFontCommand : PSCmdlet {
    /// <summary>PDF paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Return only fonts of this subtype, such as Type0 or TrueType.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public string? Subtype { get; set; }
    /// <summary>Return only fonts that need review: fonts without an embedded font file, except the standard 14 Type1 fonts, and Type0 or Identity-encoded fonts without a ToUnicode map.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter NeedsReview { get; set; }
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
        foreach (var font in document.Diagnostics().Fonts) {
            if (Subtype != null && !string.Equals(font.Subtype, Subtype, StringComparison.Ordinal)) continue;
            if (NeedsReview && !font.RequiresEmbeddingReview && !font.RequiresToUnicodeReview) continue;
            WriteObject(font);
        }
    }
}
