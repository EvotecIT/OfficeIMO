using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Flattens forms or annotations, or adds a searchable OCR text layer, writing a new PDF.</summary>
/// <example><summary>Flatten a filled form into a final copy.</summary><code>Update-OfficePdf -Path .\Forms\Access-Request-Ada.pdf -OutputPath .\Forms\Access-Request-Ada-Final.pdf -FlattenForm</code></example>
/// <example>
///   <summary>Make scans searchable.</summary>
///   <code>$ocr = New-OfficeOcrOptions -Language English, Polish
/// $null = New-Item -Path .\Scans\Searchable -ItemType Directory -Force
/// Get-ChildItem -Path .\Scans -Filter '*.pdf' | ForEach-Object {
///     $output = Join-Path -Path .\Scans\Searchable -ChildPath $_.Name
///     Update-OfficePdf -Path $_.FullName -OutputPath $output -Searchable -OcrOptions $ocr -PassThru
/// }</code>
///   <para>Adds an OCR text layer in English and Polish to each scanned PDF so the files can be searched and indexed.</para>
/// </example>
[Cmdlet("Update", "OfficePdf", DefaultParameterSetName = "Flatten", SupportsShouldProcess = true)]
[OutputType(typeof(object))]
public sealed class UpdateOfficePdfCommand : AsyncPSCmdlet {
    private readonly List<string> _inputs = new();
    /// <summary>PDF paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Flatten", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "FlattenDirectory", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "Searchable", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "SearchableDirectory", Mandatory = true, Position = 0)]
    public string[]? Path { get; set; }
    /// <summary>Destination file for a single input.</summary>
    [Parameter(ParameterSetName = "Flatten", Mandatory = true)]
    [Parameter(ParameterSetName = "FlattenLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "Searchable", Mandatory = true)]
    [Parameter(ParameterSetName = "SearchableLiteralPath", Mandatory = true)]
    public string? OutputPath { get; set; }
    /// <summary>Turn form fields into static page content.</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    public SwitchParameter FlattenForm { get; set; }
    /// <summary>Turn annotations into static page content.</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    public SwitchParameter FlattenAnnotation { get; set; }
    /// <summary>Font file used to draw form values while flattening.</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    public string? AppearanceFontPath { get; set; }
    /// <summary>Font family used to draw form values while flattening.</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    public string? AppearanceFont { get; set; }
    /// <summary>Argument transformation also accepts a plain string (with a warning) or a PSCredential (its password).</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Searchable")]
    [Parameter(ParameterSetName = "SearchableDirectory")]
    [Parameter(ParameterSetName = "SearchableLiteralPath")]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory")]
    [OfficePasswordTransformation]
    public System.Security.SecureString? Password { get; set; }
    /// <summary>After successful authentication only; never bypasses a missing password.</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Searchable")]
    [Parameter(ParameterSetName = "SearchableDirectory")]
    [Parameter(ParameterSetName = "SearchableLiteralPath")]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory")]
    public SwitchParameter IgnorePermissionRestrictions { get; set; }
    /// <summary>Native source parsing, authentication and resource settings.</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Searchable")]
    [Parameter(ParameterSetName = "SearchableDirectory")]
    [Parameter(ParameterSetName = "SearchableLiteralPath")]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory")]
    [OfficeOptionsTransformation(typeof(PdfLoadOptions))]
    public PdfLoadOptions? LoadOptions { get; set; }
    /// <summary>Refuse to replace an existing output file.</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Searchable")]
    [Parameter(ParameterSetName = "SearchableDirectory")]
    [Parameter(ParameterSetName = "SearchableLiteralPath")]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory")]
    public SwitchParameter NoClobber { get; set; }
    /// <summary>Return the flattened PdfDocument, or the recognition result with -Searchable, instead of the written FileInfo.</summary>
    [Parameter(ParameterSetName = "Flatten")]
    [Parameter(ParameterSetName = "FlattenDirectory")]
    [Parameter(ParameterSetName = "FlattenLiteralPath")]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory")]
    [Parameter(ParameterSetName = "Searchable")]
    [Parameter(ParameterSetName = "SearchableDirectory")]
    [Parameter(ParameterSetName = "SearchableLiteralPath")]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory")]
    public SwitchParameter PassThru { get; set; }
    /// <summary>Destination folder; each output keeps its input file name.</summary>
    [Parameter(ParameterSetName = "FlattenDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "SearchableDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory", Mandatory = true)]
    public string? OutputDirectory { get; set; }
    /// <summary>Literal PDF paths, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "FlattenLiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "FlattenLiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "SearchableLiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[]? LiteralPath { get; set; }
    /// <summary>Add an OCR text layer so scanned pages can be searched.</summary>
    [Parameter(ParameterSetName = "Searchable", Mandatory = true)]
    [Parameter(ParameterSetName = "SearchableDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "SearchableLiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory", Mandatory = true)]
    public SwitchParameter Searchable { get; set; }
    /// <summary>New-OfficeOcrOptions: engine, languages, Tesseract path, data directory, DPI, confidence; same type Read-/Convert-OfficeDocument -Ocr use.</summary>
    [Parameter(ParameterSetName = "Searchable")]
    [Parameter(ParameterSetName = "SearchableDirectory")]
    [Parameter(ParameterSetName = "SearchableLiteralPath")]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory")]
    [OfficeOptionsTransformation(typeof(PSWriteOffice.Models.Reader.OfficeOcrOptions))]
    public PSWriteOffice.Models.Reader.OfficeOcrOptions? OcrOptions { get; set; }
    /// <summary>Replaces -PdfOptions.</summary>
    [Parameter(ParameterSetName = "Searchable")]
    [Parameter(ParameterSetName = "SearchableDirectory")]
    [Parameter(ParameterSetName = "SearchableLiteralPath")]
    [Parameter(ParameterSetName = "SearchableLiteralPathDirectory")]
    [OfficeOptionsTransformation(typeof(PdfOcrMergeOptions))]
    public PdfOcrMergeOptions? OcrMergeOptions { get; set; }

    /// <inheritdoc />
    protected override System.Threading.Tasks.Task ProcessRecordAsync() {
        _inputs.AddRange(OfficePath.ResolveInputs(this, LiteralPath ?? Path ?? Array.Empty<string>(), LiteralPath != null));
        return System.Threading.Tasks.Task.CompletedTask;
    }

    /// <inheritdoc />
    protected override async System.Threading.Tasks.Task EndProcessingAsync() {
        if (!Searchable && !FlattenForm && !FlattenAnnotation) throw new PSArgumentException("Select FlattenForm, FlattenAnnotation or Searchable.");
        var inputs = PdfFileCommandInputs.Resolve(this, null, _inputs.ToArray(), OutputPath, OutputDirectory, NoClobber);
        var readOptions = PdfCommandUtilities.CreateReadOptions(LoadOptions, Password, IgnorePermissionRestrictions);
        var formOptions = PdfCommandUtilities.CreateFormFillerOptions(this, AppearanceFontPath, AppearanceFont, false);
        foreach (var pair in inputs) {
            if (!ShouldProcess(pair.Output, Searchable ? "Create searchable PDF" : "Flatten PDF content")) continue;
            var document = PdfDocument.Load(pair.Input, readOptions);
            object result = document;
            if (Searchable) {
                var engine = OcrOptions?.Provider;
                if (engine == null) engine = (await OfficeIMO.Ocr.Tesseract.TesseractOcr.CreateSessionAsync(
                    OcrOptions?.SessionOptions ?? new OfficeIMO.Ocr.Tesseract.TesseractOcrSessionOptions(), CancelToken).ConfigureAwait(false)).Engine;
                var recognized = await document.MakeSearchableAsync(engine, OcrMergeOptions ?? OcrOptions?.RecognitionOptions, CancelToken).ConfigureAwait(false);
                document = recognized.Document;
                result = recognized;
            } else {
                if (FlattenForm) document.Forms.Flatten(formOptions);
                if (FlattenAnnotation) document.FlattenVisualAnnotations();
                result = document;
            }
            PdfCommandUtilities.EnsureDirectory(pair.Output);
            await document.SaveAsync(pair.Output, new PdfSaveOptions { FileConflict = NoClobber ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace }, CancelToken).ConfigureAwait(false);
            WriteObject(PassThru ? result : new FileInfo(pair.Output));
        }
    }
}
