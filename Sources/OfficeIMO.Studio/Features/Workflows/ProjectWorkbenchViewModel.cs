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
    private StudioProjectSnapshot? _source;
    private string? _location;
    private CancellationTokenSource? _operation;
    private bool _disposed;

    private ScheduleTaskRow[] _allRows = [];
    private readonly Dictionary<int, string> _drafts = [];
    private int? _filteredDraft;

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
    private bool CanSave => CanEdit && Selected != null && StudioProjectSnapshot.ValidName(NewName) && NewName.Trim() != Selected.Name;

    partial void OnNewNameChanged(string value) {
        ConfirmOpen = false;
        if (Selected == null) return;
        if (value == Selected.Name) _drafts.Remove(Selected.Uid);
        else _drafts[Selected.Uid] = value;
    }

    partial void OnSelectedChanged(ScheduleTaskRow? value) {
        ConfirmOpen = false;
        NewName = value == null ? "" : _drafts.GetValueOrDefault(value.Uid, value.Name);
        SaveCopyCommand.NotifyCanExecuteChanged();
    }

    partial void OnFilterChanged(string value) => RefreshRows();
    private void RefreshRows() {
        var previous = Selected;

        string filter = Filter.Trim();
        Rows = _source == null ? [] : filter.Length == 0 ? _allRows :
            _allRows.Where(t => t.Name.Contains(filter, StringComparison.OrdinalIgnoreCase) ||
                t.Uid.ToString(_text.Culture) == filter).ToArray();
        if (previous != null && !Rows.Contains(previous) && _drafts.ContainsKey(previous.Uid))
            _filteredDraft = previous.Uid;
        var restored = _filteredDraft.HasValue ? Rows.FirstOrDefault(t => t.Uid == _filteredDraft) : null;
        if (restored != null) _filteredDraft = null;
        Selected = restored ?? (previous != null && Rows.Contains(previous) ? previous : Rows.FirstOrDefault());
        OnPropertyChanged(nameof(NoMatches));
    }

    [RelayCommand(CanExecute = nameof(CanEdit))]
    private Task OpenAsync() {
        if (_drafts.Count != 0) {
            ConfirmOpen = true;
            return Task.CompletedTask;
        }
        return PickScheduleAsync();
    }

    [ObservableProperty] private bool _confirmOpen;

    [RelayCommand]
    private void KeepEditing() => ConfirmOpen = false;

    [RelayCommand]
    private Task DiscardAndOpenAsync() {
        if (!ConfirmOpen) return Task.CompletedTask;
        ConfirmOpen = false;
        return PickScheduleAsync();
    }

    private Task PickScheduleAsync() => RunAsync(async token => {
        var path = await _dialogs().PickOpenFileAsync(_text.Get("Project.Open"),
            new StudioFileType(_text.Get("Commands.Project.Title"), ["mpp", "mpt", "mpx", "xml"]), token);
        if (path == null) return;
        var input = await _storage.ReadSnapshotAsync(path, token, ProjectLoadOptions.UntrustedDefaults.MaxInputBytes);
        var name = _storage.Describe(path).Name;
        var loaded = await Task.Run(() => StudioProjectSnapshot.Inspect(input.Bytes, name, token), token);
        token.ThrowIfCancellationRequested();
        _drafts.Clear();
        Install(path, loaded);
    });

    private void Install(string location, StudioProjectSnapshot source) {
        _filteredDraft = null;
        Selected = null;
        _source = source;
        _allRows = source.Tasks.Select(t => new ScheduleTaskRow(t.Uid, t.Name, t.StoredStart, t.StoredFinish, t.Summary, _text.Culture)).ToArray();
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
        var copy = await Task.Run(() => source.Rename(uid, name, _text.Get("Project.Failed"), token), token);
        token.ThrowIfCancellationRequested();
        string extension = source.Extension;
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
        _drafts.Remove(uid);
        Install(destination, copy with { FileName = file });
        Selected = Rows.Single(t => t.Uid == uid);
        Status = _text.Format("Project.Saved", file);
    });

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
        _allRows = [];
    }
}
