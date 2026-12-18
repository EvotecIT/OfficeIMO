using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Fills existing AcroForm fields from a hashtable, optionally flattening the result.</summary>
/// <para>Use Open-OfficePdf editing blocks for existing fields. Set initial field values with Add-OfficePdfFormField when composing a new PDF.</para>
/// <example><summary>Fill form fields into a new file.</summary><code>Set-OfficePdfFormField -Path .\Forms\Access-Request.pdf -OutputPath .\Forms\Access-Request-Ada.pdf -Value @{ Requester = 'Ada Lovelace'; System = 'ERP' }</code></example>
/// <example>
///   <summary>Generate a flattened form per employee.</summary>
///   <code>Import-Csv -Path .\HR\New-Hires.csv | ForEach-Object {
///     $values = @{
///         FullName   = $_.Name
///         Department = $_.Department
///         StartDate  = $_.StartDate
///         Laptop     = $true
///     }
///     Set-OfficePdfFormField -Path .\HR\Onboarding-Form.pdf -OutputPath ".\HR\Onboarding\$($_.EmployeeId).pdf" -Value $values -Flatten
/// }</code>
///   <para>Fills one copy of an onboarding form for each new hire from a CSV and flattens it so the values can no longer be edited.</para>
/// </example>
[Cmdlet("Set", "OfficePdfFormField", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo), typeof(PdfDocument))]
public sealed class SetOfficePdfFormFieldCommand : OfficeCmdlet {
    private readonly List<string> _inputs = new();
    /// <summary>PDF paths with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "PathDirectory", Mandatory = true, Position = 0)]
    public string[]? Path { get; set; }
    /// <summary>Destination file for a single input.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true)]
    public string? OutputPath { get; set; }
    /// <summary>Field name -> value; replaces -Field.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true)]
    [Parameter(ParameterSetName = "PathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "Document", Mandatory = true)]
    public System.Collections.Hashtable? Value { get; set; }
    /// <summary>Turn the filled fields into static page content.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter Flatten { get; set; }
    /// <summary>Leave drawing field values to the reader instead of generating appearance streams.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter KeepNeedAppearances { get; set; }
    /// <summary>Append the values as a revision instead of rewriting the file; can't be combined with -Flatten or -AppearanceFontPath.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter Incremental { get; set; }
    /// <summary>Font file used to draw field values.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "Document")]
    public string? AppearanceFontPath { get; set; }
    /// <summary>Font family used to draw field values.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "Document")]
    public string? AppearanceFont { get; set; }
    /// <summary>Argument transformation also accepts a plain string (with a warning) or a PSCredential (its password).</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [OfficePasswordTransformation]
    public System.Security.SecureString? Password { get; set; }
    /// <summary>After successful authentication only; never bypasses a missing password.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    public SwitchParameter IgnorePermissionRestrictions { get; set; }
    /// <summary>Native source parsing, authentication and resource settings.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [OfficeOptionsTransformation(typeof(PdfLoadOptions))]
    public PdfLoadOptions? LoadOptions { get; set; }
    /// <summary>Return each saved FileInfo, or the edited live document.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "PathDirectory")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter PassThru { get; set; }
    /// <summary>Destination folder; each output keeps its input file name.</summary>
    [Parameter(ParameterSetName = "PathDirectory", Mandatory = true)]
    [Parameter(ParameterSetName = "LiteralPathDirectory", Mandatory = true)]
    public string? OutputDirectory { get; set; }

    /// <summary>Refuse to replace an existing output file. Without it the command replaces the file.</summary>
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPathDirectory")]
    [Parameter(ParameterSetName = "PathDirectory")]
    public SwitchParameter NoClobber { get; set; }
    /// <summary>Literal PDF paths, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Parameter(ParameterSetName = "LiteralPathDirectory", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[]? LiteralPath { get; set; }
    /// <summary>Live PDF document; omission uses the enclosing PDF content block.</summary>
    [Parameter(ParameterSetName = "Document", ValueFromPipeline = true)]
    public PdfDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Incremental && (Flatten || AppearanceFontPath != null)) throw new PSArgumentException("Incremental revisions cannot flatten fields or use a custom appearance font.");
        var values = PdfCommandUtilities.ConvertFieldValues(Value!);
        if (ParameterSetName == "Document") {
            var document = Document ?? OfficeDocumentContext.Find<PdfDocument>()
                ?? throw new PSArgumentException("Provide Document or use an Open-OfficePdf content block.");
            if (!ShouldProcess("PDF document", "Fill PDF form fields")) return;
            Fill(document, values);
            if (PassThru) WriteObject(document);
            return;
        }
        _inputs.AddRange(OfficePath.ResolveInputs(this, LiteralPath ?? Path ?? Array.Empty<string>(), LiteralPath != null));
    }

    /// <inheritdoc />
    protected override void EndProcessing() {
        if (_inputs.Count == 0) return;
        var values = PdfCommandUtilities.ConvertFieldValues(Value!);
        foreach (var pair in PdfFileCommandInputs.Resolve(this, null, _inputs.ToArray(), OutputPath, OutputDirectory, NoClobber.IsPresent)) {
            if (!ShouldProcess(pair.Output, "Fill PDF form fields")) continue;
            using var document = PdfDocument.Load(pair.Input, PdfCommandUtilities.CreateReadOptions(LoadOptions, Password, IgnorePermissionRestrictions));
            Fill(document, values);
            PdfCommandUtilities.EnsureDirectory(pair.Output);
            document.Save(pair.Output, new PdfSaveOptions { FileConflict = NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace });
            if (PassThru) WriteObject(new FileInfo(pair.Output));
        }
    }
    private void Fill(PdfDocument document, IReadOnlyDictionary<string, string> values) {
        if (Incremental) {
            document.Forms.AppendRevision(values, new PdfIncrementalFormFieldUpdateOptions {
                KeepNeedAppearances = KeepNeedAppearances, GenerateAppearanceStreams = !KeepNeedAppearances
            });
            return;
        }
        var options = PdfCommandUtilities.CreateFormFillerOptions(this, AppearanceFontPath, AppearanceFont, KeepNeedAppearances);
        if (Flatten) {
            options ??= new PdfFormFillerOptions();
            options.Flatten = true;
        }
        document.Forms.Fill(values, options);
    }
}
