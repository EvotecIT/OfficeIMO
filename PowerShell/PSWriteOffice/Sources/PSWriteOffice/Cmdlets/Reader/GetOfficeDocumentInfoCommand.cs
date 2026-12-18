using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Reader;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Reader;

namespace PSWriteOffice.Cmdlets.Reader;

/// <summary>Inspects format, native counts and encryption without changing a source or reopening a live document.</summary>
/// <example><summary>Inventory workbook counts and protection.</summary>
/// <code>Get-ChildItem ./Reports/*.xlsx | Get-OfficeDocumentInfo | Select-Object Path, Format, SheetCount, IsEncrypted</code></example>
/// <example><summary>Inspect unsaved presentation edits.</summary>
/// <code>$presentation | Get-OfficeDocumentInfo -Detailed</code></example>
/// <example><summary>Get the presentation inspection report with feature and visual evidence.</summary>
/// <code>$policy = New-OfficePowerPointInspectionOptions -Features -Visuals
/// (Get-OfficeDocumentInfo -Document $deck -Detailed -Options $policy).Details</code>
/// <para>Details holds the PowerPointInspectionReport for a presentation.</para></example>
/// <example><summary>List what would leave with a proposal.</summary>
/// <code>(Get-OfficeDocumentInfo -Path .\Proposal.docx -HiddenData).HiddenData.Findings</code>
/// <para>Finds author and company properties, comments, tracked changes, hidden text, rows, sheets and slides, speaker notes,
/// image metadata such as GPS locations, scripts, attachments, Content Credentials and AI labels in Word, Excel, PowerPoint,
/// Visio, OpenDocument, EPUB, PDF and image files.</para></example>
/// <example><summary>Find the files in an outgoing folder that still carry comments or tracked changes.</summary>
/// <code>Get-ChildItem .\Outgoing -File | Get-OfficeDocumentInfo -HiddenData |
///     Where-Object { $_.HiddenData.Findings.Kind -contains 'Comments' -or $_.HiddenData.Findings.Kind -contains 'TrackedChanges' }</code></example>
[Cmdlet(VerbsCommon.Get, "OfficeDocumentInfo", DefaultParameterSetName = "Path")]
[OutputType(typeof(OfficeDocumentInfo))]
public sealed class GetOfficeDocumentInfoCommand : OfficeInputCmdlet {
    private OfficeInspectOptions _options = null!;

    /// <summary>Live native model or normalized Reader result. Its source path is never reopened.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Document")]
    public object Document { get; set; } = null!;
    /// <summary>Include the native format's detached inspection snapshot in Details, such as the PowerPointInspectionReport of a presentation.</summary>
    [Parameter] public SwitchParameter Detailed { get; set; }
    /// <summary>Report the metadata and hidden data that would leave with the file in HiddenData. The file is never changed.</summary>
    [Parameter(ParameterSetName = "Path")] [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter HiddenData { get; set; }
    /// <summary>Inspection, native format or Reader policy objects; hashtables are accepted.</summary>
    [Parameter] [OfficeInspectionOptionsTransformation] public object[]? Options { get; set; }
    /// <summary>Password used locally to open an encrypted source.</summary>
    [Parameter(ParameterSetName = "Path")] [Parameter(ParameterSetName = "LiteralPath")]
    [OfficePasswordTransformation] public SecureString? Password { get; set; }
    /// <summary>Content and filename selection policy.</summary>
    [Parameter(ParameterSetName = "Path")] [Parameter(ParameterSetName = "LiteralPath")]
    public ReaderDetectionMode? DetectionMode { get; set; }
    /// <summary>Maximum prefix bytes examined for content signatures.</summary>
    [Parameter(ParameterSetName = "Path")] [Parameter(ParameterSetName = "LiteralPath")]
    [ValidateRange(1, int.MaxValue)] public int? MaxProbeBytes { get; set; }
    /// <summary>Maximum container entries examined during format detection.</summary>
    [Parameter(ParameterSetName = "Path")] [Parameter(ParameterSetName = "LiteralPath")]
    [ValidateRange(1, int.MaxValue)] public int? MaxContainerEntries { get; set; }
    /// <summary>Skip structural container inspection when identifying the format.</summary>
    [Parameter(ParameterSetName = "Path")] [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter NoContainerInspection { get; set; }
    /// <summary>Immutable caller-configured format registry.</summary>
    [Parameter(ParameterSetName = "Path")] [Parameter(ParameterSetName = "LiteralPath")]
    public OfficeDocumentReader? Reader { get; set; }

    /// <inheritdoc />
    protected override Task BeginProcessingAsync() {
        _options = OfficeInspectionConfiguration.Bind(Options, Reader);
        _options.IncludeSummary = true;
        _options.IncludeContent = false;
        _options.Detailed = MyInvocation.BoundParameters.ContainsKey(nameof(Detailed)) ? Detailed.IsPresent : _options.Detailed;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(HiddenData))) _options.IncludeHiddenData = HiddenData.IsPresent;
        _options.Detection = _options.Detection == null ? new ReaderDetectionOptions {
            Mode = _options.Reader.DetectionMode, MaxProbeBytes = _options.Reader.DetectionMaxProbeBytes,
            MaxContainerEntries = _options.Reader.DetectionMaxContainerEntries,
            InspectContainers = _options.Reader.DetectionInspectContainers
        } : OfficeReadConfiguration.Copy(_options.Detection);
        if (DetectionMode.HasValue) _options.Detection.Mode = DetectionMode.Value;
        if (MaxProbeBytes.HasValue) _options.Detection.MaxProbeBytes = MaxProbeBytes.Value;
        if (MaxContainerEntries.HasValue) _options.Detection.MaxContainerEntries = MaxContainerEntries.Value;
        if (NoContainerInspection) _options.Detection.InspectContainers = false;
        if (MyInvocation.BoundParameters.ContainsKey(nameof(Password)))
            _options.Reader.OpenPassword = Password.ToPlainText();
        return Task.CompletedTask;
    }

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
        if (ParameterSetName == "Document") {
            object value = OfficeArgumentValue.Unwrap(Document)!;
            if (OfficePath.GetPipelineLiteralPaths(Document) is { } literalInputs) {
                IReadOnlyList<string> paths = ResolveInputs(literalInputs, literal: true);
                await RunBatchAsync(paths, (path, token) => Task.FromResult<object?>(OfficeDocument.Inspect(path, _options, token)), "Inspecting documents");
            } else {
                try {
                    WriteObject(value switch {
                        IOfficeDocument document => OfficeDocument.Inspect(document, _options, CancelToken),
                        OfficeIMO.Reader.OfficeDocumentReadResult read => OfficeDocument.Inspect(read, _options, CancelToken),
                        _ => throw new NotSupportedException("Live inspection is not available for " + value.GetType().FullName + ".")
                    });
                }
                catch (Exception error) when (error is not (OperationCanceledException or PipelineStoppedException or ActionPreferenceStopException)) {
                    WriteError(OfficeError.Create(error, "inspection-failed", value));
                }
            }
            return;
        }
        IReadOnlyList<string> inputs = ResolveInputs();
        await RunBatchAsync(inputs, (path, token) => Task.FromResult<object?>(OfficeDocument.Inspect(path, _options, token)), "Inspecting documents");
    }
}
