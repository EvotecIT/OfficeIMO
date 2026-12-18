using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Builds text-selection and interactive hit regions for one page.</summary>
/// <example>
///   <summary>Map a page</summary>
///   <code>Get-OfficePdfInteractionMap -Path .\Report.pdf -Page 1</code>
///   <para>Returns text-selection and link hit regions for page 1.</para>
/// </example>
/// <example>
///   <summary>Find clickable areas in a viewer</summary>
///   <code>$pdf = Open-OfficePdf -Path .\Manuals\Installation-Guide.pdf
/// $pageCount = (Get-OfficeDocumentInfo -Document $pdf).PageCount
/// $maps = foreach ($page in 1..$pageCount) {
///     Get-OfficePdfInteractionMap -Document $pdf -Page $page
/// }
/// Close-OfficePdf -Document $pdf
/// $maps | ConvertTo-Json -Depth 6 | Set-Content -Path .\Manuals\Installation-Guide.map.json</code>
///   <para>Builds the hit regions for every page of a live document so a custom viewer can highlight links and form widgets.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficePdfInteractionMap", DefaultParameterSetName = "Path")]
[OutputType(typeof(PdfPageInteractionMap))]
public sealed class GetOfficePdfInteractionMapCommand : PSCmdlet {
    /// <summary>PDF paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>One-based page to map.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public int Page { get; set; } = 1;
    /// <summary>Interaction map settings, as option objects or hashtables.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public object[]? Options { get; set; }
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
        var settings = new PdfPageInteractionOptions();
        var binder = new OfficeOptionsTransformationAttribute(typeof(PdfPageInteractionOptions));
        foreach (var option in Options ?? Array.Empty<object>()) {
            var value = OfficeArgumentValue.Unwrap(option);
            if (value is PdfPageInteractionOptions typed) settings = new PdfPageInteractionOptions { MaxTextRegions = typed.MaxTextRegions, MaxImageRegions = typed.MaxImageRegions, IncludeInvisibleText = typed.IncludeInvisibleText, IncludeTextRenderingMode3 = typed.IncludeTextRenderingMode3 };
            else if (value is System.Collections.IDictionary dictionary) settings = (PdfPageInteractionOptions)binder.ApplyTo((EngineIntrinsics)SessionState.PSVariable.GetValue("ExecutionContext"), settings, dictionary);
            else throw new PSArgumentException("Options accepts native PDF interaction settings and property overrides.");
        }
        WriteObject(PdfPageInteractionMap.Create(document.ToBytes(), Page, settings));
    }
}
