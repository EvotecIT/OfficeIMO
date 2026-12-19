using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Writes the image resources of a PDF to files in a folder.</summary>
/// <para>Images are named BaseName-0001 and so on, with the extension of their encoding. Images without a standalone file encoding are skipped.
/// An existing file is replaced; -NoClobber leaves it and reports an error.</para>
/// <example><summary>Extract the images of a report.</summary>
/// <code>Export-OfficePdfImage -Path ./report.pdf -OutputDirectory ./images</code></example>
/// <example><summary>Extract the images of page 3 without replacing files.</summary>
/// <code>Export-OfficePdfImage -Path ./report.pdf -OutputDirectory ./images -Page 3 -BaseName page3 -NoClobber</code></example>
[Cmdlet(VerbsData.Export, "OfficePdfImage", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class ExportOfficePdfImageCommand : PSCmdlet {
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
    /// <summary>Folder that receives the image files. It is created when missing. Input names are reserved, including existing PDF files when reading a pipeline.</summary>
    [Parameter(Mandatory = true, Position = 1), ValidateNotNullOrEmpty]
    public string OutputDirectory { get; set; } = string.Empty;
    /// <summary>Pages to read, such as 1, 2-4 or 1,3. All pages by default.</summary>
    [Parameter]
    [OfficePageRangeTransformation]
    public OfficePageRange? Page { get; set; }
    /// <summary>File name stem of the written images.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string BaseName { get; set; } = "image";
    /// <summary>Refuse to replace an existing file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Return the written files.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    private PdfExtractionOutput? _output;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        _output ??= new PdfExtractionOutput(this, OutputDirectory, NoClobber.IsPresent);
        PdfInspectionSource.Visit(this, ParameterSetName, Path, LiteralPath, Document, LoadOptions, Password, IgnorePermissionRestrictions, document => {
            int index = 0;
            foreach (var image in Page == null ? document.Images.Extract() : document.Images.Extract(Page.Selection)) {
                if (!image.IsImageFile || string.IsNullOrWhiteSpace(image.FileExtension)) continue;
                string name = BaseName + "-" + (++index).ToString("D4", System.Globalization.CultureInfo.InvariantCulture) + "." + image.FileExtension!.TrimStart('.');
                if (_output.Write(name, image.Bytes, "Export PDF image") is FileInfo file && PassThru) WriteObject(file);
            }
        }, _output);
    }
}
