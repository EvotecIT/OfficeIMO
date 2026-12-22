using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Internal;
using OfficeIMO.Studio.Features.Conversion;
using OfficeIMO.Studio.Infrastructure.Localization;
using OfficeIMO.Studio.Infrastructure;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Workflows;

public sealed partial class ConversionWorkbenchViewModel : ObservableObject, IDisposable {
    private readonly Func<CancellationToken, Task<IReadOnlyList<string>>> _pickFiles;
    private readonly Func<CancellationToken, Task<string?>> _pickOutputFolder;
    private readonly Func<CancellationToken, Task<string?>> _pickPackage;
    private readonly IOfficeWorkflowRunner _runner;
    private readonly IStudioLocalizer _localizer;
    private readonly IOfficePublicationGuard? _publicationGuard;
    private readonly StudioJobHistory? _jobHistory;
    private readonly StudioStorageAccess? _storage;
    private readonly Func<string, CancellationToken, Task>? _openOutput;
    private CancellationTokenSource? _cancellation;

    public ConversionWorkbenchViewModel(
        Func<CancellationToken, Task<IReadOnlyList<string>>> pickFiles,
        Func<CancellationToken, Task<string?>> pickOutputFolder,
        IOfficeWorkflowRunner? runner = null) : this(pickFiles, pickOutputFolder, runner, null) { }

    internal ConversionWorkbenchViewModel(
        Func<CancellationToken, Task<IReadOnlyList<string>>> pickFiles,
        Func<CancellationToken, Task<string?>> pickOutputFolder,
        IOfficeWorkflowRunner? runner,
        IStudioLocalizer? localizer = null,
        IOfficePublicationGuard? publicationGuard = null,
        StudioJobHistory? jobHistory = null,
        StudioStorageAccess? storage = null,
        Func<string, CancellationToken, Task>? openOutput = null,
        Func<CancellationToken, Task<string?>>? pickPackage = null,
        Func<IStudioFileDialogs>? fileDialogs = null) {
        _pickFiles = pickFiles;
        _pickPackage = pickPackage ?? (_ => Task.FromResult<string?>(null));
        _pickOutputFolder = pickOutputFolder;
        _runner = runner ?? OfficeIMO.Workflows.IWork.IWorkWorkflow.CreateRunner();
        _publicationGuard = publicationGuard;
        _localizer = localizer ?? StudioLocalization.Current;
        Jobs.CollectionChanged += (_, change) => {
            foreach (ConversionJobViewModel job in change.NewItems?.OfType<ConversionJobViewModel>() ?? []) job.PropertyChanged += OnJobChanged;
            foreach (ConversionJobViewModel job in change.OldItems?.OfType<ConversionJobViewModel>() ?? []) job.PropertyChanged -= OnJobChanged;
            if (_lossJobs.Count > 0) RefreshLossNotice();
        };
        BatchExport = new PdfBatchExportViewModel(pickOutputFolder, publicationGuard, () => IsBusy, _localizer, jobHistory,
            fileDialogs);
        BatchExport.PropertyChanged += (_, change) => {
            if (change.PropertyName == nameof(PdfBatchExportViewModel.Status)) Status = BatchExport.Status;
            if (change.PropertyName == nameof(PdfBatchExportViewModel.IsBusy)) {
                OnPropertyChanged(nameof(CanRun)); OnPropertyChanged(nameof(CanRetryFailed)); OnIsBusyChanged(IsBusy);
            }
        };
        _jobHistory = jobHistory;
        _storage = storage;
        _openOutput = openOutput;
        Routes = _runner.ConversionRoutes.Where(route => !route.RequiresImageCodec)
            .Select(route => new ConversionRouteChoice(route, _localizer)).ToArray();
        Profiles = [
            new(OfficeConversionProfile.Faithful, T("Profile.Faithful.Label", "Faithful"), T("Profile.Faithful.Description", "Keeps the content and look as close to the original as possible.")),
            new(OfficeConversionProfile.Lightweight, T("Profile.Lightweight.Label", "Lightweight"), T("Profile.Lightweight.Description", "Makes a smaller, simpler file.")),
            new(OfficeConversionProfile.PrintReady, T("Profile.PrintReady.Label", "Print ready"), T("Profile.PrintReady.Description", "Arranges the pages for printing.")),
            new(OfficeConversionProfile.TextOnly, T("Profile.TextOnly.Label", "Text focused"), T("Profile.TextOnly.Description", "Keeps text and tables. Pictures, charts and other visuals can be left out."))
        ];
        ConflictPolicies = [
            new(OfficeFileConflictPolicy.Rename, T("Conflict.Rename.Label", "Keep both files"), T("Conflict.Rename.Description", "The new file gets a number in its name.")),
            new(OfficeFileConflictPolicy.Fail, T("Conflict.Fail.Label", "Skip that file"), T("Conflict.Fail.Description", "The existing file stays as it is, and that conversion is reported as failed.")),
            new(OfficeFileConflictPolicy.Replace, T("Conflict.Replace.Label", "Replace the old file"), T("Conflict.Replace.Description", "The old file is replaced only after the new one has been checked."))
        ];
        SelectedConflict = ConflictPolicies[0];
        _introductoryStatus = T("Status.FilesFirst", "Add files or drop them here. Studio lists the conversions available for them.");
        Status = _introductoryStatus;
    }

    public IReadOnlyList<ConversionRouteChoice> Routes { get; }
    /// <summary>Durable local DOC/DOCX/TXT folder processing.</summary>
    public PdfBatchExportViewModel BatchExport { get; }

    public IReadOnlyList<WorkflowProfileChoice> Profiles { get; }

    /// <summary>The purposes the selected file's conversion can be tuned for.</summary>
    public IReadOnlyList<WorkflowProfileChoice> AvailableProfiles => SelectedJob is { } job
        ? Profiles.Where(profile => job.OutputProfiles.Contains(profile.Value)).ToArray() : [];

    public WorkflowProfileChoice? SelectedProfile {
        get => Profiles.FirstOrDefault(profile => profile.Value == SelectedJob?.OutputProfile);
        set { if (value is not null && SelectedJob is { CanEditOptions: true } job && job.OutputProfiles.Contains(value.Value)) job.OutputProfile = value.Value; }
    }

    public IReadOnlyList<WorkflowConflictChoice> ConflictPolicies { get; }

    public ObservableCollection<ConversionJobViewModel> Jobs { get; } = new();

    [ObservableProperty]
    private WorkflowConflictChoice _selectedConflict = null!;

    [ObservableProperty]
    private ConversionJobViewModel? _selectedJob;

    [ObservableProperty]
    private string _outputFolder = string.Empty;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(CanRun))]
    private bool _isBusy;

    [ObservableProperty]
    private double _progressFraction;

    [ObservableProperty]
    private string _status = string.Empty;

    public bool HasJobs => Jobs.Count > 0;

    /// <summary>Shows the folder job's review while retaining the ordinary conversion queue unchanged.</summary>
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasRunBar))]
    private bool _isFolderJobReviewVisible;

    private readonly string _introductoryStatus;

    /// <summary>The run bar appears once there is work or news; an empty queue already explains how to start.</summary>
    public bool HasRunBar => !IsFolderJobReviewVisible && (HasJobs || IsBusy || !string.Equals(Status, _introductoryStatus, StringComparison.Ordinal));

    partial void OnStatusChanged(string value) => OnPropertyChanged(nameof(HasRunBar));
    public bool CanRun => CanEditQueue && Jobs.Any(job => job.IsPending);
    public string RunLabel => Jobs.Count(job => job.IsPending) is var pending && pending > 1
        ? _localizer.FormatOrDefault("Conversion.Run.Many", "Convert {0:N0} files", pending) : T("Run.One", "Convert");
    public bool CanRetryFailed => CanEditQueue && Jobs.Any(job => job.OffersRetry);
    public bool CanCancel => IsBusy;
    public bool CanChooseConflictPolicy => string.IsNullOrWhiteSpace(OutputFolder) || OfficeStorageIdentity.GetLocalPath(OutputFolder) is not null;
    partial void OnOutputFolderChanged(string value) {
        OnPropertyChanged(nameof(CanChooseConflictPolicy));
    }
    public bool CanEditQueue => !IsBusy && !BatchExport.IsBusy;
    public string QueueSummary => Jobs.Count == 0
        ? T("Queue.Empty", "No jobs")
        : _localizer.Format("Conversion.Queue.Count", Jobs.Count);

    partial void OnIsBusyChanged(bool value) {
        OnPropertyChanged(nameof(HasRunBar));
        BatchExport.RefreshHostState();
        OnPropertyChanged(nameof(CanCancel));
        OnPropertyChanged(nameof(CanEditQueue));
        OnPropertyChanged(nameof(CanRetryFailed));
        RunQueueCommand.NotifyCanExecuteChanged();
        RetryFailedCommand.NotifyCanExecuteChanged();
        AddFilesCommand.NotifyCanExecuteChanged();
        AddPackageCommand.NotifyCanExecuteChanged();
        RemoveSelectedCommand.NotifyCanExecuteChanged();
        ClearQueueCommand.NotifyCanExecuteChanged();
        UseInputRouteCommand.NotifyCanExecuteChanged();
        DismissUnmatchedInputsCommand.NotifyCanExecuteChanged();
    }

    [RelayCommand(CanExecute = nameof(CanEditQueue))]
    private async Task AddFilesAsync(CancellationToken cancellationToken) {
        IReadOnlyList<string> paths = await _pickFiles(cancellationToken).ConfigureAwait(true);
        if (IsBusy) return;
        if (paths.Count == 0) return;
        // Chosen files work like dropped ones: each starts as the format people want most, and a PDF waits for the choice.
        AddPaths(_unmatchedInputs.Concat(paths).Distinct(StringComparer.Ordinal).ToArray());
    }

    [RelayCommand(CanExecute = nameof(CanEditQueue))]
    private async Task AddPackageAsync(CancellationToken cancellationToken) {
        string? path = await _pickPackage(cancellationToken).ConfigureAwait(true);
        if (path is null || !CanEditQueue) return;
        string name = _storage?.Describe(path).Name ?? Path.GetFileName(path);
        if (Path.GetExtension(name).ToLowerInvariant() is not (".pages" or ".numbers" or ".key")) {
            Status = T("Package.Unsupported", "Choose a Pages, Numbers, or Keynote directory package.");
            return;
        }
        AddDroppedPaths([path]);
    }

    /// <summary>Queues files dropped onto Studio through the same route matching as the file picker.</summary>
    internal bool AddDroppedPaths(IReadOnlyList<string> paths) {
        if (IsBusy || !CanEditQueue || paths.Count == 0) return false;
        AddPaths(_unmatchedInputs.Concat(paths).Distinct(StringComparer.Ordinal).ToArray());
        return true;
    }

    /// <summary>Queues one file for the route that turns its format into the requested target extension.</summary>
    internal bool QueueForTarget(string path, string targetExtension) {
        if (IsBusy || !CanEditQueue) return false;
        ConversionRouteChoice? route = TargetsFor(path).FirstOrDefault(choice =>
            string.Equals(choice.Route.TargetExtension, NormalizeExtension(targetExtension), StringComparison.OrdinalIgnoreCase));
        if (route is null) return false;
        AddPaths([path], route);
        return true;
    }

    private string SourceExtension(string path) =>
        OfficeConversionCapabilityCatalog.GetSourceExtension(_storage?.Describe(path).Name ?? Path.GetFileName(path));

    /// <summary>What a file can become, one conversion per format, the most useful first.</summary>
    private IReadOnlyList<ConversionRouteChoice> TargetsFor(string path) {
        string extension = SourceExtension(path).ToLowerInvariant();
        if (!_targets.TryGetValue(extension, out IReadOnlyList<ConversionRouteChoice>? targets)) {
            _targets[extension] = targets = DocumentConversion.RoutesFrom(extension, Routes.Select(choice => choice.Route))
                .Select(route => Routes.First(choice => ReferenceEquals(choice.Route, route))).ToArray();
        }
        return targets;
    }

    private readonly Dictionary<string, IReadOnlyList<ConversionRouteChoice>> _targets = new(StringComparer.Ordinal);

    /// <summary>
    /// The format a file starts with: the only one it has, an editable document for Pages, Numbers and Keynote, or PDF.
    /// Files without any of these, such as PDFs, wait for the person to choose.
    /// </summary>
    private static ConversionRouteChoice? DefaultTarget(IReadOnlyList<ConversionRouteChoice> targets) =>
        targets.Count == 1 ? targets[0]
            : targets.FirstOrDefault(choice => ConversionJobViewModel.IsEditableIWorkRoute(choice.Route.Id))
                ?? targets.FirstOrDefault(choice => choice.Route.TargetExtension == ".pdf");

    private void AddPaths(IReadOnlyList<string> paths, ConversionRouteChoice? chosen = null) {
        var unmatched = new List<string>();
        int added = 0;
        int skipped = 0;
        int skippedForLimit = 0;
        var unreadable = new List<string>();
        var identities = new HashSet<(string Route, string Input)>();
        try {
            foreach (ConversionJobViewModel job in Jobs) {
                identities.Add((job.Route.Route.Id, InputIdentity(job.InputPath)));
            }
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException) {
            Status = _localizer.FormatOrDefault("Conversion.Add.IdentityFailed", "A queued input could not be inspected. Remove or restore it before adding files: {0}", exception.Message);
            return;
        }
        foreach (string path in paths) {
            string fileName = _storage?.Describe(path).Name ?? Path.GetFileName(path);
            IReadOnlyList<ConversionRouteChoice> targets = TargetsFor(path);
            ConversionRouteChoice? route = chosen is null ? DefaultTarget(targets)
                : targets.FirstOrDefault(choice => choice.Route.TargetExtension == chosen.Route.TargetExtension);
            if (route is null) {
                unmatched.Add(path);
                skipped++;
                continue;
            }
            string fullPath;
            try {
                fullPath = OfficeStorageIdentity.Normalize(path);
                if (!identities.Add((route.Route.Id, InputIdentity(fullPath)))) {
                    skipped++;
                    continue;
                }
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException) {
                unreadable.Add(fileName);
                skipped++;
                continue;
            }
            if (Jobs.Count >= OfficeWorkflowRunner.MaxBatchRequestCount) {
                skippedForLimit++;
                continue;
            }
            var job = new ConversionJobViewModel(fullPath, route, _localizer, fileName, targets) {
                OutputProfile = route.Route.SupportedOutputProfiles.First()
            };
            Jobs.Add(job);
            SelectedJob ??= job;
            added++;
        }
        NotifyQueueChanged();
        SetUnmatchedInputs(unmatched);
        Status = skippedForLimit > 0
            ? _localizer.FormatOrDefault("Conversion.Queue.Limit", "The queue is limited to {0:N0} jobs; {1:N0} additional file(s) were not added.", OfficeWorkflowRunner.MaxBatchRequestCount, skippedForLimit)
            : HasUnmatchedInputs
            ? UnmatchedInputMessage
            : added == 0
            ? _localizer.FormatOrDefault("Conversion.Add.NoNewFiles", "These files are already in the list.")
            : skipped == 0
                ? _localizer.FormatOrDefault("Conversion.Add.Success", "Added {0:N0} {1}.", added, added == 1 ? T("Queue.File", "file") : T("Queue.Files", "files"))
                : _localizer.FormatOrDefault("Conversion.Add.SkippedInputs", "Added {0:N0}; skipped {1:N0} duplicate, unsupported, or uninspectable file(s).", added, skipped);
        if (unreadable.Count > 0) {
            string message = _localizer.FormatOrDefault("Conversion.Add.Unreadable", "Couldn’t open: {0}. Check that the files still exist and that you can read them.",
                string.Join(", ", unreadable.Take(5)) + (unreadable.Count > 5 ? "…" : string.Empty));
            // On its own when nothing else happened; otherwise it follows what happened to the other files.
            Status = unreadable.Count == paths.Count ? message : Status + " " + message;
        }
    }

    [RelayCommand]
    private async Task ChooseOutputFolderAsync(CancellationToken cancellationToken) {
        string? path = await _pickOutputFolder(cancellationToken).ConfigureAwait(true);
        if (!string.IsNullOrWhiteSpace(path)) OutputFolder = path;
    }

    [RelayCommand(CanExecute = nameof(CanEditQueue))]
    private void RemoveSelected() {
        if (IsBusy || SelectedJob is null) return;
        int index = Jobs.IndexOf(SelectedJob);
        Jobs.Remove(SelectedJob);
        SelectedJob = Jobs.Count == 0 ? null : Jobs[Math.Min(index, Jobs.Count - 1)];
        NotifyQueueChanged();
    }

    [RelayCommand(CanExecute = nameof(CanEditQueue))]
    private void ClearQueue() {
        if (IsBusy) return;
        foreach (ConversionJobViewModel job in Jobs) job.PropertyChanged -= OnJobChanged;
        Jobs.Clear();
        SetUnmatchedInputs([]);
        SelectedJob = null;
        ProgressFraction = 0D;
        Status = T("Queue.Cleared", "Queue cleared.");
        NotifyQueueChanged();
    }

    [RelayCommand(CanExecute = nameof(CanRun))]
    private Task RunQueueAsync() => RunJobsAsync(Jobs.Where(job => job.IsPending).ToArray());

    /// <summary>Counts only what happened, such as “3 converted · 1 failed”.</summary>
    private string DescribeOutcomes() => string.Join(" · ", new (string Key, string Text, int Count)[] {
        ("Completed", "{0:N0} converted", Jobs.Count(job => job.State == ConversionJobState.Completed)),
        ("Password", "{0:N0} waiting for a password", Jobs.Count(job => job.State == ConversionJobState.Failed && job.NeedsPassword)),
        ("Failed", "{0:N0} failed", Jobs.Count(job => job.State == ConversionJobState.Failed && !job.NeedsPassword)),
        ("Cancelled", "{0:N0} cancelled", Jobs.Count(job => job.State == ConversionJobState.Cancelled)),
        ("Unconfirmed", "{0:N0} to check", Jobs.Count(job => job.State == ConversionJobState.Unconfirmed))
    }.Where(outcome => outcome.Count > 0).Select(outcome => _localizer.FormatOrDefault("Conversion.Outcome." + outcome.Key, outcome.Text, outcome.Count)));

    [RelayCommand(CanExecute = nameof(CanRetryFailed))]
    private Task RetryFailedAsync() => RunJobsAsync(Jobs.Where(job => job.OffersRetry).ToArray());

    private async Task RunJobsAsync(ConversionJobViewModel[] candidates) {
        if (IsBusy || candidates.Length == 0) return;
        if (string.IsNullOrWhiteSpace(OutputFolder) && candidates.Any(job => _storage?.UsesProviderPublication(job.InputPath) == true)) {
            Status = T("Output.ProviderFolderRequired", "Choose an output folder before converting provider documents.");
            return;
        }
        _cancellation?.Dispose();
        var operationCancellation = new CancellationTokenSource();
        _cancellation = operationCancellation;
        IsBusy = true;
        ProgressFraction = 0D;
        var conversionOptions = candidates.ToDictionary(job => job.Id, job => job.CreateConversionOptions());
        var routeOptions = candidates.ToDictionary(job => job.Id, job => job.CreateRouteOptions());
        OfficeFileConflictPolicy conflictPolicy = SelectedConflict.Value;
        foreach (ConversionJobViewModel job in candidates) job.PrepareAttempt();
        ForgetLoss(candidates);
        var history = new Dictionary<string, StudioJobRecord>(StringComparer.Ordinal);
        bool ownerStarted = false;
        StudioStorageAccess.DirectoryInputSession? directoryInputs = null;

        try {
            directoryInputs = _storage?.CreateDirectoryInputs(candidates.Select(job => job.InputPath));
            string folder = OutputFolder;
            if (!string.IsNullOrWhiteSpace(folder)) folder = StudioStorageAccess.RequireLocalOutputFolder(folder, _localizer);
            var requests = new List<OfficeWorkflowRequest>(candidates.Length);
            foreach (var candidate in candidates) requests.Add(CreateRequest(candidate, conversionOptions[candidate.Id], routeOptions[candidate.Id], conflictPolicy, folder, directoryInputs, operationCancellation.Token));
            if (_jobHistory is not null) {
                foreach (OfficeWorkflowRequest request in requests) {
                    history.Add(request.Id, _jobHistory.Start(T("Job.Title", "Conversion"), request.InputPath,
                        request.OutputPath, operationCancellation.Cancel, batch: candidates.Length > 1));
                }
            }
            using IDisposable? execution = _jobHistory is null ? null : await _jobHistory.EnterAsync(operationCancellation.Token).ConfigureAwait(true);
            var progress = new Progress<OfficeWorkflowProgress>(update => {
                if (!ReferenceEquals(_cancellation, operationCancellation) || !IsBusy) return;
                ProgressFraction = update.OverallFraction;
                Status = _localizer.GetOrDefault($"Workflow.Progress.{update.Stage}", update.Message);
                candidates.FirstOrDefault(item => item.Id == update.RequestId)?.ReportProgress(update);
                if (history.TryGetValue(update.RequestId, out StudioJobRecord? entry)) entry.Report(update);
            });
            ownerStarted = true;
            IReadOnlyList<OfficeWorkflowResult> results = await _runner
                .RunBatchAsync(requests, progress, operationCancellation.Token)
                .ConfigureAwait(true);
            var received = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeWorkflowResult result in results) {
                ConversionJobViewModel? job = candidates.FirstOrDefault(item => item.Id == result.RequestId);
                if (job is null || !received.Add(result.RequestId)) {
                    throw new InvalidOperationException("The workflow runner returned an unexpected job result.");
                }
                job.Apply(result);
                if (history.TryGetValue(result.RequestId, out StudioJobRecord? entry))
                    entry.Complete(result.Status, result.OutputPath, result.Summary, result.Recovery, hasNotes: job.HasNotes);
            }
            foreach (ConversionJobViewModel job in candidates.Where(job => !received.Contains(job.Id))) {
                job.EndWithoutResult(operationCancellation.IsCancellationRequested,
                    operationCancellation.IsCancellationRequested
                        ? T("Job.NotStarted", "Cancelled before this job started; completed outputs were retained.")
                        : T("Job.NoResult", "No result was returned. Check the output folder before starting another attempt."));
                if (history.TryGetValue(job.Id, out StudioJobRecord? entry)) {
                    if (operationCancellation.IsCancellationRequested) entry.Complete(OfficeWorkflowStatus.Canceled, null, job.Summary!);
                    else entry.Unconfirmed(job.Summary!);
                }
            }
            ReportLoss(candidates);
            Status = DescribeOutcomes();
            ProgressFraction = 1D;
        } catch (Exception exception) {
            string message = T("Job.UnconfirmedOutput", "The runner stopped without a result. Check the output folder before starting another attempt.");
            bool cancelledBeforeStart = !ownerStarted && exception is OperationCanceledException && operationCancellation.IsCancellationRequested;
            if (cancelledBeforeStart) message = T("Job.NotStarted", "Cancelled before this job started; completed outputs were retained.");
            foreach (ConversionJobViewModel job in candidates.Where(job => job.State is ConversionJobState.Queued or ConversionJobState.Running)) {
                if (!ownerStarted && !cancelledBeforeStart) job.FailBeforeExecution(exception.Message);
                else job.EndWithoutResult(cancelledBeforeStart, message);
            }
            foreach (StudioJobRecord entry in history.Values.Where(entry => entry.IsActive)) {
                if (cancelledBeforeStart) entry.Complete(OfficeWorkflowStatus.Canceled, null, message);
                else entry.Unconfirmed(message);
            }
            Status = _localizer.FormatOrDefault("Conversion.Queue.Failed", "The conversion queue could not finish: {0}", exception.Message);
        } finally {
            try { directoryInputs?.Dispose(); }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException) { Status += " " + error.Message; }
            IsBusy = false;
            if (ReferenceEquals(_cancellation, operationCancellation)) _cancellation = null;
            operationCancellation.Dispose();
            NotifyQueueChanged();
        }
    }

    [RelayCommand]
    private void Cancel() => _cancellation?.Cancel();

    public void Dispose() {
        BatchExport.Dispose();
        _cancellation?.Cancel();
        ClearOutputPreview();
    }

    private OfficeWorkflowRequest CreateRequest(ConversionJobViewModel job, OfficeConversionOptions options, IOfficeConversionRouteOptions? routeOptions, OfficeFileConflictPolicy conflictPolicy, string folder, StudioStorageAccess.DirectoryInputSession? directoryInputs, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (string.IsNullOrWhiteSpace(folder) && _storage?.UsesProviderPublication(job.InputPath) == true) {
            throw new InvalidOperationException(T("Output.ProviderFolderRequired", "Choose an output folder before converting provider documents."));
        }
        string directory = string.IsNullOrWhiteSpace(folder)
            ? Path.GetDirectoryName(job.InputPath)!
            : StudioStorageAccess.RequireLocalOutputFolder(folder, _localizer);
        string outputPath = Path.Combine(
            directory,
            Path.GetFileNameWithoutExtension(job.FileName) + NormalizeExtension(job.Route.Route.TargetExtension));
        OfficeWorkflowDirectoryPackageInput? package = directoryInputs?.CreatePackageInput(job.InputPath);
        return new OfficeWorkflowRequest {
            Id = job.Id,
            Operation = OfficeWorkflowOperation.Convert,
            InputPath = job.InputPath,
            InputStream = package is null ? _storage?.CreateWorkflowInput(job.InputPath) : null,
            InputDirectoryPackage = package,
            OutputPath = outputPath,
            ConversionRouteId = job.Route.Route.Id,
            PdfPassword = job.IsPdfSource && job.Password.Length > 0 ? job.Password : null,
            OutputProfile = job.OutputProfile,
            ConversionOptions = options,
            RouteOptions = routeOptions,
            PublicationGuard = _publicationGuard,
            FileConflict = conflictPolicy
        };
    }

    private void NotifyQueueChanged() {
        OnPropertyChanged(nameof(HasJobs));
        OnPropertyChanged(nameof(ShowsInvitation));
        OnPropertyChanged(nameof(HasRunBar));
        OnPropertyChanged(nameof(CanRun));
        OnPropertyChanged(nameof(CanRetryFailed));
        OnPropertyChanged(nameof(QueueSummary));
        OnPropertyChanged(nameof(RunLabel));
        RefreshSharedTargets();
        RunQueueCommand.NotifyCanExecuteChanged();
        RetryFailedCommand.NotifyCanExecuteChanged();
    }

    private static string NormalizeExtension(string extension) => extension.StartsWith('.') ? extension : "." + extension;

    private string InputIdentity(string location) => _storage?.UsesProviderPublication(location) == true
        ? OfficeStorageIdentity.Normalize(location) : OfficePathIdentity.GetPathIdentityKey(location);

    private string T(string suffix, string fallback) =>
        _localizer.GetOrDefault("Conversion." + suffix, fallback);
}
