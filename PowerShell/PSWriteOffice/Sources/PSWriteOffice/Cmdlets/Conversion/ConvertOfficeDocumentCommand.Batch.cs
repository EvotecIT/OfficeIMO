using System.Management.Automation;
using OfficeIMO;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Conversion;

public sealed partial class ConvertOfficeDocumentCommand {
    /// <summary>Portable job definition to run or preview; relative paths resolve against this file.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Job")]
    public string? JobPath { get; set; }

    /// <summary>Preview selected inputs and proposed destinations without output or checkpoint writes.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Job")]
    public SwitchParameter Plan { get; set; }

    /// <summary>New durable run report outside the source, output, checkpoint and job trees.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Job")]
    public string? ReportPath { get; set; }

    /// <summary>Traverse child directories when selecting a folder.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter Recurse { get; set; }

    /// <summary>Select these source extensions from directories.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public string[]? Extension { get; set; }

    /// <summary>Maximum discovered files, including skipped inputs; zero selects the largest supported bound.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [ValidateRange(0, int.MaxValue - 1)]
    public int MaxFiles { get; set; } = 1_000_000;

    /// <summary>Maximum simultaneous conversions.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [ValidateRange(1, 32)]
    public int ThrottleLimit { get; set; } = 4;

    /// <summary>Continue a checkpointed batch, verifying completed output hashes before reuse.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public SwitchParameter Resume { get; set; }

    /// <summary>Retry failed checkpoint items while retaining verified completed outputs.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Job")]
    public SwitchParameter RetryFailed { get; set; }

    /// <summary>Checkpoint manifest file. With Resume, defaults to .officeimo-batch.json in the output folder.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public string? CheckpointPath { get; set; }

    /// <summary>Accept an intentionally empty selection without an error.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Job")]
    public SwitchParameter AllowEmpty { get; set; }

    /// <summary>Save the portable batch definition instead of executing it; returns its FileInfo.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public string? SaveJob { get; set; }

    /// <summary>Display name stored in the saved definition.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public string? JobName { get; set; }

    /// <summary>Admitted environment-variable reference for source passwords in a saved job.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public string? PasswordVariable { get; set; }

    /// <summary>Separate environment-variable reference for PDF source passwords in a mixed-format job.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public string? PdfPasswordVariable { get; set; }

    private OfficeBatchOptions CaptureBatch() {
        if (ParameterSetName == "Job") {
            string path = OfficePath.ResolveInput(SessionState, JobPath!, literal: true).Single();
            var job = OfficeBatchOptions.Load(path);
            job.RetryFailed |= RetryFailed.IsPresent;
            job.AllowEmpty |= AllowEmpty.IsPresent;
            OfficeWorkflowCommandUtilities.ConfigureBatch(job);
            return job;
        }
        if (string.IsNullOrWhiteSpace(OutputDirectory))
            throw new PSArgumentException("Specify OutputDirectory for this batch.");
        string output = OfficePath.ResolveOutput(SessionState, OutputDirectory!, directory: true);
        string[] directories = _inputs.Where(Directory.Exists).ToArray();
        string target = OfficeFormatSelection.Parse(To)!.For(directories.Length == 0 ? _inputs
            : Extension?.Select(NormalizeExtension) ?? Array.Empty<string>()).Extension;
        if (directories.Length > 1 || directories.Length == 1 && _inputs.Count != 1)
            throw new PSArgumentException("Select one directory or a set of files for a portable batch.");
        string? checkpoint = CheckpointPath == null ? Resume
            ? System.IO.Path.Combine(output, ".officeimo-batch.json") : null
            : OfficePath.ResolveOutput(SessionState, CheckpointPath, directory: false);
        if (RetryFailed && checkpoint == null)
            throw new PSArgumentException("RetryFailed requires Resume, CheckpointPath or a saved checkpoint job.");
        if (checkpoint != null && FileConflict == OfficeFileConflictPolicy.Rename)
            throw new PSArgumentException("Checkpointed batches retain their exact output names and cannot use AutoRename.");
        var batch = new OfficeBatchOptions {
            Name = JobName,
            InputDirectory = directories.SingleOrDefault(),
            InputPaths = directories.Length == 0 ? _inputs.ToArray() : null,
            OutputDirectory = output,
            TargetExtension = target,
            ConversionRouteId = Route,
            ConversionOptions = CaptureInputFormat(),
            OutputProfile = OutputProfile,
            FileConflict = checkpoint == null ? FileConflict : OfficeFileConflictPolicy.Fail,
            SkipExistingOutputs = NoClobber.IsPresent,
            SkipUpToDate = SkipUpToDate.IsPresent,
            Recursive = Recurse.IsPresent,
            Extensions = Extension,
            ResumeFrom = checkpoint,
            RetryFailed = RetryFailed.IsPresent,
            MaxParallelism = ThrottleLimit,
            MaxFiles = MaxFiles == 0 ? int.MaxValue - 1 : MaxFiles,
            MaxInputBytes = MaxInputBytes,
            MaxOutputBytes = MaxOutputBytes,
            MaxXmlCharactersInPart = MaxXmlCharactersInPart,
            SourcePasswordEnvironmentVariable = PasswordVariable,
            PdfPasswordEnvironmentVariable = PdfPasswordVariable,
            AllowEmpty = AllowEmpty.IsPresent
        };
        OfficeWorkflowCommandUtilities.ConfigureBatch(batch);
        var routes = Options == null && Theme == null && Route == null && From == null && Page == null && !Dpi.HasValue && !HasOcrRequest ? null : SelectRoutes(batch);
        var conversion = CaptureOptions(_inputs, target, routes);
        batch.ConversionOptions = conversion;
        batch.OutputProfile = conversion.OutputProfile;
        batch.MaxInputBytes = conversion.MaxInputBytes;
        batch.MaxOutputBytes = conversion.MaxOutputBytes;
        batch.MaxXmlCharactersInPart = conversion.MaxXmlCharactersInPart;
        return batch;
    }

    /// <summary>The routes a batch selection uses, so options bind only to the settings those routes read. Planning writes nothing.</summary>
    private IReadOnlyList<OfficeConversionCapability> SelectRoutes(OfficeBatchOptions batch) {
        var selected = new RouteCollector();
        OfficeBatchPlan plan = OfficeConverter.PlanAsync(batch, selected, CancelToken).GetAwaiter().GetResult();
        if (plan.Discovered == 0 && plan.Failed > 0 && plan.Diagnostics.Count > 0) throw new PSArgumentException(plan.Diagnostics[plan.Diagnostics.Count - 1]);
        return OfficeConverter.Routes.Where(route => selected.Contains(route.Id)).ToArray();
    }

    private sealed class RouteCollector : IProgress<OfficeBatchPlanItem> {
        private readonly HashSet<string> _ids = new(StringComparer.OrdinalIgnoreCase);
        public void Report(OfficeBatchPlanItem value) { if (value.RouteId != null) lock (_ids) _ids.Add(value.RouteId); }
        internal bool Contains(string id) { lock (_ids) return _ids.Contains(id); }
    }

    private async Task ConvertBatchAsync() {
        if (HasOcrRequest && !TargetsEpub) { await ConvertOcrBatchAsync(); return; }
        OfficeBatchOptions batch = CaptureBatch();
        // Capture provider paths before the first await. Native planning never resolves secret references.
        string? reportPath = ReportPath == null ? null : OfficePath.ResolveOutput(SessionState, ReportPath, directory: false);
        string? savedPath = SaveJob == null ? null : OfficePath.ResolveOutput(SessionState, SaveJob, directory: false);
        if (Plan && (reportPath != null || savedPath != null))
            throw new PSArgumentException("Plan cannot be combined with ReportPath or SaveJob because it performs no writes.");
        if (savedPath != null) {
            if (reportPath != null) throw new PSArgumentException("SaveJob saves a definition; ReportPath records an executed attempt.");
            if (ShouldProcess(savedPath, "Save conversion job")) {
                batch.Save(savedPath, fileConflict: File.Exists(savedPath) && !NoClobber.IsPresent ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail);
                WriteObject(new FileInfo(savedPath));
            }
            return;
        }
        if (PasswordVariable != null || PdfPasswordVariable != null || JobName != null)
            throw new PSArgumentException("JobName and password-variable references require SaveJob.");
        if (Plan) {
            var plan = await OfficeConverter.PlanAsync(batch, cancellationToken: CancelToken);
            SetSummary(plan);
            WriteObject(plan);
            if (!plan.CanRun && !(batch.AllowEmpty && plan.Selected == 0 && plan.Failed == 0))
                WriteError(new ErrorRecord(new InvalidOperationException("The conversion plan requires attention. Inspect its diagnostics before execution."),
                    "OfficeDocumentPlanInvalid", ErrorCategory.InvalidResult, plan));
            return;
        }
        if (!ShouldProcess(batch.OutputDirectory, "Convert document batch")) return;
        batch.ReportPath = reportPath;
        batch.ResolveEnvironmentVariable = Environment.GetEnvironmentVariable;
        OfficeBatchReport report = await OfficeConverter.ConvertBatchAsync(batch, new ItemProgress(this), CancelToken);
        WriteProgress(new ProgressRecord(1, "Convert documents", "Finished") { RecordType = ProgressRecordType.Completed });
        OfficeWorkflowCommandUtilities.WriteSavedJobOutcome(this, report.Summary, report, ReportVariable,
            batch.AllowEmpty, itemResults: true);
    }

    private sealed class ItemProgress(ConvertOfficeDocumentCommand command) : IProgress<OfficeBatchItemReport> {
        private int _processed;
        public void Report(OfficeBatchItemReport item) {
            // Retain failures and skipped observations as well as successful conversion reports.
            command.WriteObject(item.Status == OfficeBatchItemStatus.Completed && item.Report != null ? (object)item.Report : item);
            if (item.Status == OfficeBatchItemStatus.Completed && !item.Reused && item.Report != null)
                command.OpenPublishedOutput(item.Report);
            int processed = System.Threading.Interlocked.Increment(ref _processed);
            if (processed == 1 || processed % 100 == 0)
                command.WriteProgress(new ProgressRecord(1, "Convert documents", $"Processed {processed} files"));
        }
    }
}
