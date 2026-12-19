using System.Management.Automation;
using System.Security;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Writes the files embedded in a PDF to a folder.</summary>
/// <para>Each file keeps its embedded file name, made safe for the file system; names repeated in one run are numbered.
/// An existing file is replaced; -NoClobber leaves it and reports an error.</para>
/// <example><summary>Extract every attachment.</summary>
/// <code>Export-OfficePdfAttachment -Path ./invoice.pdf -OutputDirectory ./attachments</code></example>
/// <example><summary>Extract one attachment without replacing an existing file.</summary>
/// <code>Export-OfficePdfAttachment -Path ./invoice.pdf -OutputDirectory ./attachments -Name data.xml -NoClobber</code></example>
[Cmdlet(VerbsData.Export, "OfficePdfAttachment", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class ExportOfficePdfAttachmentCommand : PSCmdlet {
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
    /// <summary>Folder that receives the files. It is created when missing. Input names are reserved, including existing PDF files when reading a pipeline.</summary>
    [Parameter(Mandatory = true, Position = 1), ValidateNotNullOrEmpty]
    public string OutputDirectory { get; set; } = string.Empty;
    /// <summary>Attachment name or file name to select. All attachments by default.</summary>
    [Parameter]
    public string? Name { get; set; }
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
            foreach (var attachment in document.Attachments.Extract()) {
                if (!PdfAttachmentSelection.Matches(attachment, Name)) continue;
                string name = string.IsNullOrWhiteSpace(attachment.UnicodeFileName) ? attachment.FileName : attachment.UnicodeFileName!;
                if (_output.Write(name, attachment.Bytes, "Export PDF attachment") is FileInfo file && PassThru) WriteObject(file);
            }
        }, _output);
    }
}
