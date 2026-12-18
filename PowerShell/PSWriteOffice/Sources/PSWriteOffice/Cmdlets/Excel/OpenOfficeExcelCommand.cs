using System.Management.Automation;
using System.Security;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Opens a workbook for explicit editing, or atomically saves a completed content block.</summary>
/// <para>Opening preserves the workbook's theme and encryption. A failed block leaves its source unchanged.</para>
/// <example><summary>Open a literal file from the pipeline.</summary>
/// <code>$workbook = Get-Item -LiteralPath './Review[final].xlsx' | Open-OfficeExcel
/// $workbook | Close-OfficeExcel</code></example>
/// <example><summary>Edit and save an existing workbook.</summary>
/// <code>Open-OfficeExcel -Path ./Report.xlsx {
///     ExcelSheet 'Data' { Set-OfficeExcelCell -Address B2 -Value 'Reviewed' }
/// }</code></example>
/// <example>
/// <summary>Update a cell in an existing workbook</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Q3-Sales.xlsx {
///     ExcelSheet 'Summary' {
///         Set-OfficeExcelCell B1 (Get-Date)
///     }
/// }</code>
/// <para>Opens the Q3 sales workbook, stamps the review date on the Summary sheet and saves it back when the block ends.</para>
/// </example>
/// <example>
/// <summary>Add the latest tickets to a tracker</summary>
/// <code>$newTickets = Import-OfficeCsv -Path .\Exports\Tickets-2026-10-26.csv
/// Open-OfficeExcel -Path .\Reports\Helpdesk.xlsx {
///     ExcelSheet 'Tickets' {
///         Add-OfficeExcelTableRow -Table Tickets -InputObject $newTickets
///         ExcelConditionalFormat -Header AgeDays -Table Tickets -Color Accent2
///     }
/// }</code>
/// <para>Appends the tickets exported overnight to the Tickets table and adds a data bar to the age column, then saves the tracker in place.</para>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficeExcel", SupportsShouldProcess = true, DefaultParameterSetName = "Path")]
[OutputType(typeof(ExcelDocument), typeof(FileInfo))]
public sealed class OpenOfficeExcelCommand : AsyncPSCmdlet {
    /// <summary>Workbook path with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Literal workbook path; accepts FileInfo.FullName and provider PSPath.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    [ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Edit a local workbook and save only after the block completes successfully.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 0)]
    [ValidateNotNull]
    public ScriptBlock? Content { get; set; }

    /// <summary>Return a read-only live workbook; authoring blocks require writable input.</summary>
    [Parameter()]
    public SwitchParameter ReadOnly { get; set; }

    /// <summary>Source password as a SecureString, credential, or warned plaintext value.</summary>
    [Parameter()]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }

    /// <summary>Native save options or a hashtable, applied only to a completed local content block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficeExcelSaveOptionsTransformation, ValidateNotNull]
    public ExcelSaveOptions? SaveOptions { get; set; }

    /// <summary>Explicitly accept native-save reductions in a completed local content block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter AllowLoss { get; set; }

    /// <summary>Native load options or a hashtable for a local workbook, for example package limits. Access mode, persistence and password come from the other parameters.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficeOptionsTransformation(typeof(ExcelLoadOptions)), ValidateNotNull]
    public ExcelLoadOptions? LoadOptions { get; set; }

    /// <summary>Loads a local workbook with the engine's limits for files from outside. Use -LoadOptions instead to set the limits yourself.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter Untrusted { get; set; }

    /// <summary>Maximum parallel workers; omission preserves the native execution policy.</summary>
    [Parameter()]
    [ValidateRange(1, int.MaxValue)]
    public int? MaxDegreeOfParallelism { get; set; }

    /// <summary>Return the saved FileInfo from a completed local content block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter PassThru { get; set; }

    /// <summary>Open the saved file in its registered application after a local block completes.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter Show { get; set; }

    /// <inheritdoc />
    protected override Task ProcessRecordAsync() {
        if (ReadOnly && Content != null)
            throw new PSArgumentException("ReadOnly cannot be combined with an authoring content block.");
        if (Content == null && (SaveOptions != null || MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss)) || PassThru || Show))
            throw new PSArgumentException("SaveOptions, AllowLoss, PassThru and Show require a local content block; use Save-OfficeExcel for a live workbook.");

        if (Untrusted.IsPresent && LoadOptions != null)
            throw new PSArgumentException("Use either -Untrusted or -LoadOptions.", nameof(Untrusted));
        ExcelLoadOptions? loadOptions = Untrusted.IsPresent ? ExcelLoadOptions.UntrustedDefaults : LoadOptions;
        string? password = Password.ToPlainText();
        // The local branch does not await: authoring stays on the PowerShell pipeline thread.
        bool literal = ParameterSetName == "LiteralPath";
        foreach (string source in OfficePath.ResolveInput(SessionState, literal ? LiteralPath : Path, literal)) {
            if (Content == null) {
                ReturnLive(ExcelDocumentService.LoadDocument(source, ReadOnly.IsPresent, autoSave: false, password, loadOptions));
                continue;
            }
            if (!ShouldProcess(source, "Save Excel workbook")) continue;
            ExcelSaveOptions options = ExcelDocumentService.NativeSaveOptions(SaveOptions,
                MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss)) ? AllowLoss.IsPresent : (bool?)null,
                password: null, passwordBound: false);
            OfficeContentSave saved = OfficeContentLifecycle.Run(source, isNew: false, options.FileConflict, options.LossPolicy == OfficeLossPolicy.Report,
                path => ApplyExecution(ExcelDocumentService.LoadDocument(path, readOnly: false, autoSave: false, password, loadOptions)),
                document => { using (ExcelDslContext.Enter(document)) Content!.InvokeReturnAsIs(); },
                (document, path, _) => OfficeContentLifecycle.SaveStage(options, () => document.Save(path, options)), CancelToken,
                error => ThrowTerminatingError(OfficeError.NativeSave(error, source)));
            if (saved.Report is { HasLoss: true } report) WriteWarning(OfficeSaveCmdlet.LossWarning(saved.File.FullName, report));
            if (Show) OfficeShow.Open(saved.File.FullName);
            if (PassThru) WriteObject(saved.File);
        }
        return Task.CompletedTask;
    }

    private ExcelDocument ApplyExecution(ExcelDocument document) {
        try {
            if (MaxDegreeOfParallelism.HasValue) document.Execution.MaxDegreeOfParallelism = MaxDegreeOfParallelism.Value;
            return document;
        } catch { document.Dispose(); throw; }
    }

    private void ReturnLive(ExcelDocument document) {
        ApplyExecution(document);
        try { WriteObject(document); }
        catch { document.Dispose(); throw; }
    }
}
