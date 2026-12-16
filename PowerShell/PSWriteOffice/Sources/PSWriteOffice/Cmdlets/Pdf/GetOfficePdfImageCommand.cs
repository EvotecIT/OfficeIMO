using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Lists the image resources of a PDF. Use Export-OfficePdfImage to write them to files.</summary>
/// <example><summary>List the images on the first two pages.</summary>
/// <code>Get-OfficePdfImage -Path ./report.pdf -Page 1-2</code></example>
/// <example>
///   <summary>Extract product photos.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-OfficePdfImage -Path .\Marketing\Catalog-2026.pdf -Page '3-18' | Measure-Object
/// Export-OfficePdfImage -Path .\Marketing\Catalog-2026.pdf -Page '3-18' -OutputDirectory .\Marketing\Photos -BaseName 'catalog-2026'</code>
///   <para>Counts the images on the catalog pages, then saves them to a folder with a common file name prefix.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficePdfImage", DefaultParameterSetName = "Path")]
[OutputType(typeof(PdfExtractedImage))]
public sealed class GetOfficePdfImageCommand : PSCmdlet {
    /// <summary>PDF file with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Literal PDF file, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>Live PDF document.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true)]
    public PdfDocument? Document { get; set; }
    /// <summary>Password that opens an encrypted file.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }
    /// <summary>Read a file whose permissions restrict content extraction.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter IgnorePermissionRestrictions { get; set; }
    /// <summary>Load options or a hashtable of their properties.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficeOptionsTransformation(typeof(PdfLoadOptions))]
    public PdfLoadOptions? LoadOptions { get; set; }
    /// <summary>Pages to read, such as 1, 2-4 or 1,3. All pages by default.</summary>
    [Parameter]
    [OfficePageRangeTransformation]
    public OfficePageRange? Page { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() => PdfInspectionSource.Visit(this, ParameterSetName, Path, LiteralPath, Document, LoadOptions, Password, IgnorePermissionRestrictions,
        document => WriteObject(Page == null ? document.Images.Extract() : document.Images.Extract(Page.Selection), enumerateCollection: true));
}
