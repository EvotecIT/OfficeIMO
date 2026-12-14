using OfficeIMO.Epub;
using System.Management.Automation;
using System.Security;
using OfficeIMO;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Conversion;

/// <summary>Converts files through OfficeIMO's native routes and portable batch engine.</summary>
/// <para>Writes each completed file's conversion evidence as it finishes. Paths resolve through the FileSystem provider before background execution; LiteralPath preserves wildcard characters. Saved jobs use the same contract as Studio and the CLI.</para>
/// <para>Use -WhatIf to preview destination writes or -Confirm to prompt before a write.</para>
/// <example>
///   <summary>Convert one document to PDF.</summary>
///   <code>Convert-OfficeDocument -Path ./report.docx -OutputPath ./report.pdf</code>
/// </example>
/// <example>
///   <summary>Convert a PDF to an EPUB that preserves each page as an image.</summary>
///   <code>Convert-OfficeDocument -Path ./report.pdf -OutputPath ./report.epub -Options @{ Layout = 'FixedLayout' }</code>
/// </example>
/// <example>
///   <summary>Convert a file pipeline and retain complete batch counts.</summary>
///   <code>Get-ChildItem ./reports -Filter *.docx | Convert-OfficeDocument -To Pdf -OutputDirectory ./pdf -SummaryVariable summary
/// $summary</code>
/// </example>
/// <example>
///   <summary>Save and preview a portable conversion job.</summary>
///   <code>Convert-OfficeDocument -Path ./reports -Recurse -To Pdf -OutputDirectory ./pdf -SaveJob ./reports.officejob.json
/// Convert-OfficeDocument -JobPath ./reports.officejob.json -Plan</code>
/// </example>
/// <example>
///   <summary>Accumulate literal HTML pipeline records into one PDF.</summary>
///   <code>'&lt;h1&gt;Review&lt;/h1&gt;', '&lt;p&gt;Approved.&lt;/p&gt;' | Convert-OfficeDocument -Text { $_ } -From Html -To Pdf -OutputPath ./review.pdf</code>
/// </example>
[Cmdlet("Convert", "OfficeDocument", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(OfficeConversionReport), typeof(OfficeBatchItemReport), typeof(OfficeBatchPlan), typeof(FileInfo), typeof(string))]
public sealed partial class ConvertOfficeDocumentCommand : AsyncPSCmdlet {
    private readonly List<string> _inputs = new();

    /// <summary>Input files or folders, with FileSystem provider wildcard expansion. Piped paths with OutputPath bind through Document.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "PathFile")]
    [SupportsWildcards]
    [ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Input files or folders without wildcard expansion; accepts FileInfo.FullName and provider PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPathFile")]
    [Alias("FullName", "PSPath")]
    [ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Single-file destination. Its extension selects the target when To is omitted.</summary>
    [Parameter(Mandatory = true, Position = 1, ParameterSetName = "PathFile")]
    [Parameter(Mandatory = true, Position = 1, ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public string? OutputPath { get; set; }

    /// <summary>Destination folder for a batch.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public string? OutputDirectory { get; set; }

    /// <summary>Target format family, such as Pdf or Word, or an exact physical extension, such as .doc or .docx. Optional when OutputPath names the target.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Path")]
    [Parameter(Mandatory = true, ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(Mandatory = true, ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    [ArgumentCompleter(typeof(OfficeFormatCompleter))]
    public string? To { get; set; }

    /// <summary>Format-owned settings, typed conversion options, or property hashtables.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public object[]? Options { get; set; }

    /// <summary>Reader profile for EPUB output. Kobo output uses the .kepub.epub suffix: an OutputPath with another name is rejected, and generated output names use that suffix.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public EpubReaderProfile EpubReaderProfile { get; set; }

    /// <summary>Convert supported raster pixels to grayscale with an e-ink EPUB profile.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter EpubGrayscale { get; set; }

    /// <summary>Built-in theme, shared theme object or document/template theme for Markdown to Word/PowerPoint and HTML to Word. Overrides route-option themes. Advanced creation settings are execution-only in saved jobs.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    [OfficeThemeTransformation]
    [ValidateNotNull]
    public OfficeThemeInput? Theme { get; set; }

    /// <summary>Runtime source password; saved definitions contain references rather than password values.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }

    /// <summary>Exact executable route identifier from Get-OfficeDocumentCapability -Conversion.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public string? Route { get; set; }

    /// <summary>Output intent, subject to the selected route's supported profiles.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public OfficeConversionProfile OutputProfile { get; set; } = OfficeConversionProfile.Faithful;

    /// <summary>Reject a conversion that reports fidelity loss before publishing its output.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter FailOnLoss { get; set; }

    /// <summary>Explicitly accept the native legacy Word importer's reported reductions.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter AllowLegacyImportLoss { get; set; }

    /// <summary>Apply verified lossless compression to PDF output.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter CompressPdf { get; set; }

    /// <summary>Leave existing file-input outputs unchanged and report their inputs as skipped. In-memory sources refuse an existing destination.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Skip a file whose existing output has a strictly newer UTC modification time.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter SkipUpToDate { get; set; }

    /// <summary>Choose a unique destination name when the requested output exists or another input of the batch has it. Without it, two inputs with one output name refuse the batch before anything is written.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter AutoRename { get; set; }

    /// <summary>Maximum source bytes per file.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    [ValidateRange(1L, long.MaxValue)]
    public long MaximumInputBytes { get; set; } = 64L * 1024 * 1024;

    /// <summary>Maximum serialized output bytes per file.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    [ValidateRange(1L, long.MaxValue)]
    public long MaximumOutputBytes { get; set; } = 256L * 1024 * 1024;

    /// <summary>Maximum XML characters in one package part.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "PathFile")]
    [Parameter(ParameterSetName = "LiteralPathFile")]
    [Parameter(ParameterSetName = "Text")]
    [Parameter(ParameterSetName = "Document")]
    [ValidateRange(1L, long.MaxValue)]
    public long MaximumXmlCharactersInPart { get; set; } = 10L * 1024 * 1024;

    /// <summary>Final batch counts or single-file evidence assigned before any terminal batch error.</summary>
    [Parameter]
    public string? SummaryVariable { get; set; }

    /// <inheritdoc />
    protected override Task BeginProcessingAsync() {
        OfficeWorkflowCommandUtilities.RegisterConversions();
        return Task.CompletedTask;
    }

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
        ValidateShow();
        if (ParameterSetName == "Job") return;
        if (ParameterSetName == "Text") {
            if (HasOcrRequest) throw new PSArgumentException("OCR requires an original image/PDF path or an existing OCR review.");
            CaptureTextRecord(); return;
        }
        if (ParameterSetName == "Document") {
            if (To == null && OutputPath == null) throw new PSArgumentException("Specify To, or an OutputPath whose extension selects the target format.");
            // Piped path strings land here when OutputPath is present; they keep Path's wildcard semantics.
            if (OfficeArgumentValue.Unwrap(Document) is string path) AddInput(path, literal: false);
            else if (OfficePath.GetPipelineLiteralPaths(Document) is { } paths)
                foreach (string literalPath in paths) AddInput(literalPath, literal: true);
            else await ConvertLiveDocumentAsync();
            return;
        }
        bool literal = ParameterSetName.StartsWith("LiteralPath", StringComparison.Ordinal);
        foreach (string path in literal ? LiteralPath : Path) AddInput(path, literal);
    }

    private void AddInput(string path, bool literal) {
        foreach (string input in OfficePath.ResolveInput(SessionState, path, literal, allowDirectory: !IsSingleFile)) {
            int limit = IsSingleFile ? 1 : MaximumFiles == 0 ? int.MaxValue : MaximumFiles;
            if (_inputs.Count >= limit) throw new PSArgumentException("The input selection exceeds MaximumFiles or the single-file destination limit.");
            _inputs.Add(input);
        }
    }

    private bool IsSingleFile => ParameterSetName.EndsWith("File", StringComparison.Ordinal) ||
        ParameterSetName == "Document" && OutputPath != null;

    /// <inheritdoc />
    protected override async Task EndProcessingAsync() {
        ValidateShow();
        if (ParameterSetName == "Text") {
            if (_textRecords != null) await ConvertTextAsync(_textRecords.ToString());
            return;
        }
        if (ParameterSetName == "Document" && _inputs.Count == 0) return;
        if (NoClobber && AutoRename) throw new PSArgumentException("NoClobber and AutoRename cannot be combined.");
        if (AsString && OutputPath != null) throw new PSArgumentException("AsString and OutputPath cannot be combined.");
        if (IsSingleFile) await ConvertFileAsync();
        else if (AsString) await ConvertFilesToTextAsync();
        else await ConvertBatchAsync();
    }

    // The switches decide; without them a complete OfficeConversionOptions object keeps its own policy.
    private OfficeFileConflictPolicy FileConflict => NoClobber ? OfficeFileConflictPolicy.Fail :
        AutoRename ? OfficeFileConflictPolicy.Rename : CompleteOptions?.FileConflict ?? OfficeFileConflictPolicy.Replace;

    private OfficeConversionOptions? CompleteOptions {
        get {
            object? value = Options is { Length: 1 } ? Options[0] : null;
            while (value is PSObject wrapped && !ReferenceEquals(value, wrapped.BaseObject)) value = wrapped.BaseObject;
            return value as OfficeConversionOptions;
        }
    }

    private void SetSummary(object value) {
        if (!string.IsNullOrWhiteSpace(SummaryVariable)) SessionState.PSVariable.Set(SummaryVariable, value);
    }

    private async Task ConvertFileAsync() {
        if (_inputs.Count != 1) throw new PSArgumentException("Select exactly one file with OutputPath.");
        string output = OfficePath.ResolveOutput(SessionState, OutputPath!, directory: false);
        if (OfficeFormatSelection.Parse(To) is { } target && !target.Matches(System.IO.Path.GetExtension(output)))
            throw new PSArgumentException("To and the OutputPath extension must name the same target format.");
        var options = CaptureOptions(_inputs, System.IO.Path.GetExtension(output));
        if (!UsesOcr) OfficeWorkflowCommandUtilities.EnsureSupportedInput(_inputs[0], output, options);
        if (!ShouldProcess(output, "Convert document")) return;
        if (OfficeBatchOutputSelection.ObserveSkip(_inputs[0], output, skipExisting: NoClobber.IsPresent, skipUpToDate: SkipUpToDate.IsPresent) is { } skipped) {
            SetSummary(skipped);
            WriteObject(skipped);
            return;
        }
        var result = await ConvertFileOutputAsync(output, async () => UsesOcr
            ? await ConvertOcrPathAsync(_inputs[0], output, options, CancelToken)
            : await OfficeConverter.ConvertAsync(_inputs[0], output, options, CancelToken));
        SetSummary(result);
        WriteObject(result);
        OpenPublishedOutput(result);
    }

    /// <summary>Attaches PowerShell destination metadata to native output failures while preserving their exception and report.</summary>
    private async Task<OfficeConversionReport> ConvertFileOutputAsync(string output, Func<Task<OfficeConversionReport>> convert) {
        try { return await convert(); }
        catch (OfficeConversionException error) when (error.Report.Diagnostics.Any(diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ConversionOutputFailed)) {
            ThrowTerminatingError(OfficeError.Create(error, OfficeDiagnosticCodes.ConversionOutputFailed, output, ErrorCategory.WriteError));
            throw;
        }
    }

}
