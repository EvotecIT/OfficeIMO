using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Internal;
using OfficeIMO.Project;
using OfficeIMO.Studio.Infrastructure;
using OfficeIMO.Studio.Infrastructure.Localization;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Workflows;

public sealed record ScheduleTaskRow(int Uid, string Name, DateTime? StoredStart, DateTime? StoredFinish, bool Summary, System.Globalization.CultureInfo Culture) {
    public string Start => StoredStart?.ToString("g", Culture) ?? "—";
    public string Finish => StoredFinish?.ToString("g", Culture) ?? "—";
}

/// <summary>Inspects a captured schedule. Every rename prepares a separate, strictly verified file.</summary>
public sealed partial class ProjectWorkbenchViewModel : ObservableObject, IDisposable {
    private readonly Func<IStudioFileDialogs> _dialogs;
    private readonly StudioStorageAccess _storage;
    private readonly IOfficePublicationGuard? _guard;
    private readonly IStudioLocalizer _text;
    private Snapshot? _source;
    private string? _location;
    private CancellationTokenSource? _operation;
    private bool _disposed;

    private sealed record Snapshot(byte[] Bytes, string FileName, ProjectInspection Info, ScheduleTaskRow[] Tasks, string Notices);

    internal ProjectWorkbenchViewModel(Func<IStudioFileDialogs> dialogs, StudioStorageAccess storage,
        IOfficePublicationGuard? guard, IStudioLocalizer localizer) {
        _dialogs = dialogs;
        _storage = storage;
        _guard = guard;
        _text = localizer;
    }

    internal IEnumerable<string> OwnedLocations => _location == null ? [] : [_location];
    internal bool OwnsPath(string path) => _location != null && OfficeStorageIdentity.AreEquivalent(path, _location);

    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanEdit)), NotifyCanExecuteChangedFor(nameof(OpenCommand), nameof(SaveCopyCommand))]
    private bool _isBusy;
    [ObservableProperty] private string _fileName = "";
    [ObservableProperty] private string _summary = "";
    [ObservableProperty] private string _diagnostics = "";
    [ObservableProperty] private string _status = "";
    [ObservableProperty] private bool _loaded;
    [ObservableProperty] private string _filter = "";
    [ObservableProperty] private IReadOnlyList<ScheduleTaskRow> _rows = [];
    [ObservableProperty] private ScheduleTaskRow? _selected;
    [ObservableProperty, NotifyCanExecuteChangedFor(nameof(SaveCopyCommand))] private string _newName = "";

    public bool CanEdit => !_disposed && !IsBusy;
    public bool NoMatches => Loaded && Rows.Count == 0;
    private bool CanSave => CanEdit && Selected != null && !string.IsNullOrWhiteSpace(NewName) &&
        NewName.Trim() != Selected.Name && !NewName.Any(char.IsControl) && NewName.Length <= 255;

    partial void OnSelectedChanged(ScheduleTaskRow? value) {
        NewName = value?.Name ?? "";
        SaveCopyCommand.NotifyCanExecuteChanged();
    }

    partial void OnFilterChanged(string value) => RefreshRows();
    private void RefreshRows() {
        string filter = Filter.Trim();
        Rows = _source == null ? [] : filter.Length == 0 ? _source.Tasks :
            _source.Tasks.Where(t => t.Name.Contains(filter, StringComparison.OrdinalIgnoreCase) ||
                t.Uid.ToString(_text.Culture) == filter).ToArray();
        Selected = Rows.FirstOrDefault();
        OnPropertyChanged(nameof(NoMatches));
    }

    [RelayCommand(CanExecute = nameof(CanEdit))]
    private Task OpenAsync() => RunAsync(async token => {
        var path = await _dialogs().PickOpenFileAsync(_text.Get("Project.Open"),
            new StudioFileType(_text.Get("Commands.Project.Title"), ["mpp", "mpt", "mpx", "xml"]), token);
        if (path == null) return;
        var input = await _storage.ReadSnapshotAsync(path, token, ProjectLoadOptions.UntrustedDefaults.MaxInputBytes);
        var name = _storage.Describe(path).Name;
        var loaded = await Task.Run(() => Inspect(input.Bytes, name, token), token);
        token.ThrowIfCancellationRequested();
        Install(path, loaded);
    });

    private Snapshot Inspect(byte[] bytes, string name, CancellationToken token) {
        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.SourceName = name;
        using var buffer = new MemoryStream(bytes, false);
        using var plan = ProjectDocument.Load(buffer, limits, token);
        var info = plan.Inspect(token);
        var rows = new List<ScheduleTaskRow>(info.TaskCount);
        foreach (var task in plan.AllTasks) {
            token.ThrowIfCancellationRequested();
            if (task.Uid <= 0 || task.IsNull == true) continue;
            rows.Add(new(task.Uid, task.Name ?? "", task.Start,
                task.Finish, task.IsSummary, _text.Culture));
        }
        return new(bytes, name, info, rows.ToArray(), Findings(info.ReadDiagnostics.Concat(plan.Validate(token).Diagnostics)));
    }

    private static string Findings(IEnumerable<OfficeDiagnostic> diagnostics) => string.Join(Environment.NewLine,
        diagnostics.Take(100).Select(d => $"{d.Code}  {d.Location}  {d.Message}"));

    private void Install(string location, Snapshot source) {
        Selected = null;
        _source = source;
        _location = location;
        FileName = source.FileName;
        var info = source.Info;
        Summary = info.DefaultSaveFormat.ToString().ToUpperInvariant() + "  ·  " + _text.Format("Project.Summary", info.TaskCount, info.ResourceCount, info.AssignmentCount);
        Diagnostics = source.Notices;
        Loaded = true;
        if (Filter.Length == 0) RefreshRows();
        else Filter = "";
    }

    [RelayCommand(CanExecute = nameof(CanSave))]
    private Task SaveCopyAsync() => RunAsync(async token => {
        var source = _source!;
        int uid = Selected!.Uid;
        string name = NewName.Trim();
        var copy = await Task.Run(() => Rename(source, uid, name, token), token);
        token.ThrowIfCancellationRequested();
        string extension = source.Info.DefaultSaveFormat switch {
            ProjectFileFormat.Xml => ".xml",
            ProjectFileFormat.Mpx4 => ".mpx",
            ProjectFileFormat.Mpt8 or ProjectFileFormat.Mpt9 or ProjectFileFormat.Mpt12 or ProjectFileFormat.Mpt14 => ".mpt",
            ProjectFileFormat.Mpp8 or ProjectFileFormat.Mpp9 or ProjectFileFormat.Mpp12 or ProjectFileFormat.Mpp14 => ".mpp",
            _ => throw new InvalidDataException(_text.Get("Project.Invalid"))
        };
        var destination = await _dialogs().PickSaveFileAsync(_text.Get("Project.Save"),
            Path.GetFileNameWithoutExtension(source.FileName) + "-" + _text.Get("Project.Copy") + extension,
            new StudioFileType(_text.Get("Commands.Project.Title"), [extension.TrimStart('.')]), token);
        if (destination == null) return;
        string file = _storage.Describe(destination).Name;
        if (!Path.GetExtension(file).Equals(extension, StringComparison.OrdinalIgnoreCase) ||
            file.Equals("Global.mpt", StringComparison.OrdinalIgnoreCase))
            throw new IOException(_text.Get("Project.Invalid"));
        async Task Authorize(CancellationToken ct) {
            ct.ThrowIfCancellationRequested();
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (_storage.UsesProviderPublication(destination))
                throw new IOException(_text.Get("Project.LocalCopy"));
            _storage.EnsureWritableLocation(destination);
            if (OwnsPath(destination) || (_guard != null && !await _guard.CanPublishAsync(destination, false, ct)))
                throw new IOException(_text.Get("Project.Protected"));
        }
        await Authorize(token);
        await StudioLocalPublication.WriteVerifiedAsync(destination, copy.Bytes, null, Authorize, token, _text);
        Install(destination, copy with { FileName = file });
        Selected = Rows.Single(t => t.Uid == uid);
        Status = _text.Format("Project.Saved", file);
    });

    private Snapshot Rename(Snapshot source, int uid, string name, CancellationToken token) {
        var limits = ProjectLoadOptions.UntrustedDefaults;
        limits.SourceName = source.FileName;
        limits.AccessMode = DocumentAccessMode.ReadWrite;
        using var input = new MemoryStream(source.Bytes, false);
        using var plan = ProjectDocument.Load(input, limits, token);
        plan.Tasks.GetByUid(uid).Name = name;
        var options = new ProjectSaveOptions { Format = source.Info.DefaultSaveFormat, MaxOutputBytes = limits.MaxInputBytes };
        var report = plan.AssessSave(options, token);
        if (report.HasErrors || report.HasLoss) throw new InvalidDataException(Findings(report.Diagnostics));
        using var output = new MemoryStream();
        plan.Save(output, options, token);
        var result = Inspect(output.ToArray(), source.FileName, token);
        if (result.Info.DefaultSaveFormat != options.Format || result.Info.ResourceCount != source.Info.ResourceCount ||
            result.Info.AssignmentCount != source.Info.AssignmentCount || result.Info.DependencyCount != source.Info.DependencyCount ||
            !source.Tasks.Select(t => t.Uid == uid ? t with { Name = name } : t).SequenceEqual(result.Tasks))
            throw new InvalidDataException(_text.Get("Project.Failed"));
        return result;
    }

    private async Task RunAsync(Func<CancellationToken, Task> action) {
        if (!CanEdit) return;
        using var operation = new CancellationTokenSource();
        _operation = operation;
        IsBusy = true;
        Status = "";
        Diagnostics = _source?.Notices ?? "";
        try { await action(operation.Token); }
        catch (OperationCanceledException) when (operation.IsCancellationRequested) { }
        catch (Exception ex) when (ex is not OutOfMemoryException and not StackOverflowException) {
            Status = _text.Get("Project.Failed");
            Diagnostics = ex.Message;
        } finally {
            _operation = null;
            IsBusy = false;
        }
    }

    [RelayCommand]
    private void Cancel() => _operation?.Cancel();

    public void Dispose() {
        _disposed = true;
        Cancel();
        _source = null;
    }
}
