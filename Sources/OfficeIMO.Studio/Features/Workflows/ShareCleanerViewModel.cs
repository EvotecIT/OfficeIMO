using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using OfficeIMO.Internal;
using OfficeIMO.Studio.Features.Sharing;
using OfficeIMO.Studio.Infrastructure;
using OfficeIMO.Studio.Infrastructure.Localization;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Workflows;

/// <summary>One kind of hidden data in the open file, with the user's choice to remove it.</summary>
public sealed partial class ShareCleanerItem : ObservableObject {
    private readonly Action _changed;

    internal ShareCleanerItem(StudioShareItem item, IStudioLocalizer text, Action changed) {
        _changed = changed;
        Id = item.Id;
        Title = text.Format("Share.Counted", text.Get("Share.Kind." + item.Id + ".Title"), item.Count);
        Detail = text.Get("Share.Kind." + item.Id + ".Detail");
        Examples = string.Join(" · ", item.Examples);
        CanRemove = item.CanRemove;
        _isSelected = item.Selected;
    }

    internal string Id { get; }
    public string Title { get; }
    public string Detail { get; }
    public string Examples { get; }
    public bool CanRemove { get; }
    [ObservableProperty] private bool _isSelected;
    partial void OnIsSelectedChanged(bool value) => _changed();
}

/// <summary>Clean before sharing: lists the hidden data in a file and saves a checked copy without what the user chose. The file itself stays as it is.</summary>
public sealed partial class ShareCleanerViewModel : ObservableObject, IDisposable {
    private readonly Func<IStudioFileDialogs> _dialogs;
    private readonly StudioStorageAccess _storage;
    private readonly IOfficePublicationGuard? _guard;
    private readonly IStudioLocalizer _text;
    private StudioShareSnapshot? _source;
    private string? _location;
    private CancellationTokenSource? _operation;
    private bool _disposed;

    internal ShareCleanerViewModel(Func<IStudioFileDialogs> dialogs, StudioStorageAccess storage,
        IOfficePublicationGuard? guard, IStudioLocalizer localizer) {
        _dialogs = dialogs;
        _storage = storage;
        _guard = guard;
        _text = localizer;
    }

    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanEdit)), NotifyCanExecuteChangedFor(nameof(OpenCommand), nameof(SaveCopyCommand))]
    private bool _isBusy;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(NothingFound), nameof(HasUsual), nameof(HasOthers))] private bool _loaded;
    [ObservableProperty] private string _fileName = "";
    [ObservableProperty] private string _status = "";
    [ObservableProperty] private string _details = "";
    [ObservableProperty] private bool _hasWholeFileCredentials;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasUsual), nameof(NothingFound))] private IReadOnlyList<ShareCleanerItem> _usual = [];
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasOthers), nameof(NothingFound))] private IReadOnlyList<ShareCleanerItem> _others = [];

    public bool CanEdit => !_disposed && !IsBusy;
    public bool HasUsual => Usual.Count > 0;
    public bool HasOthers => Others.Count > 0;
    public bool NothingFound => Loaded && !HasUsual && !HasOthers;
    private IEnumerable<string> Chosen => Usual.Concat(Others).Where(static item => item is { IsSelected: true, CanRemove: true }).Select(static item => item.Id);
    private bool CanSave => CanEdit && _source != null && Chosen.Any();

    [RelayCommand(CanExecute = nameof(CanEdit))]
    private Task OpenAsync() => RunAsync(async token => {
        string? path = await _dialogs().PickOpenFileAsync(_text.Get("Share.Open"),
            new StudioFileType(_text.Get("Commands.CleanForSharing.Title"), StudioShareSnapshot.Extensions), token);
        if (path == null) return;
        var input = await _storage.ReadSnapshotAsync(path, token, StudioShareSnapshot.MaxInputBytes);
        string name = _storage.Describe(path).Name;
        StudioShareSnapshot file = await Task.Run(() => StudioShareSnapshot.Inspect(input.Bytes, name, token), token);
        token.ThrowIfCancellationRequested();
        _source = file;
        _location = path;
        FileName = name;
        ShareCleanerItem[] items = file.Items.Select(item => new ShareCleanerItem(item, _text, SaveCopyCommand.NotifyCanExecuteChanged)).ToArray();
        Usual = items.Where(static item => item.IsSelected).ToArray();
        Others = items.Where(static item => !item.IsSelected).ToArray();
        HasWholeFileCredentials = file.HasWholeFileCredentials;
        Loaded = true;
    });

    [RelayCommand(CanExecute = nameof(CanSave))]
    private Task SaveCopyAsync() => RunAsync(async token => {
        StudioShareSnapshot source = _source!;
        string[] chosen = Chosen.ToArray();
        StudioShareCopy copy = await Task.Run(() => source.Clean(chosen, token), token);
        token.ThrowIfCancellationRequested();
        string extension = Path.GetExtension(source.FileName);
        string? destination = await _dialogs().PickSaveFileAsync(_text.Get("Share.Save"),
            _text.Format("Share.CopyName", Path.GetFileNameWithoutExtension(source.FileName)) + extension,
            new StudioFileType(_text.Get("Commands.CleanForSharing.Title"), [extension.TrimStart('.')]), token);
        if (destination == null) return;
        string file = _storage.Describe(destination).Name;
        if (!Path.GetExtension(file).Equals(extension, StringComparison.OrdinalIgnoreCase)) throw new IOException(_text.Get("Share.Invalid"));
        async Task Authorize(CancellationToken ct) {
            ct.ThrowIfCancellationRequested();
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (_storage.UsesProviderPublication(destination)) throw new IOException(_text.Get("Project.LocalCopy"));
            _storage.EnsureWritableLocation(destination);
            if (OfficeStorageIdentity.AreEquivalent(destination, _location!) || (_guard != null && !await _guard.CanPublishAsync(destination, false, ct)))
                throw new IOException(_text.Get("Project.Protected"));
        }
        await Authorize(token);
        await StudioLocalPublication.WriteVerifiedAsync(destination, copy.Bytes, null, Authorize, token, _text);
        Status = _text.Format(copy.IsComplete ? "Share.Saved" : "Share.SavedIncomplete", file);
        Details = string.Join(Environment.NewLine, new[] {
            Names("Share.Removed", copy.Items.Where(static item => item.Removed > 0).Select(static item => item.Id)),
            Names("Share.Kept", copy.Items.Where(static item => item.Kept > 0).Select(static item => item.Id))
        }.Where(static line => line.Length > 0));
    });

    private string Names(string key, IEnumerable<string> ids) {
        string names = string.Join(", ", ids.Select(id => _text.Get("Share.Kind." + id + ".Title")));
        return names.Length == 0 ? "" : _text.Format(key, names);
    }

    private async Task RunAsync(Func<CancellationToken, Task> action) {
        if (!CanEdit) return;
        using var operation = new CancellationTokenSource();
        _operation = operation;
        IsBusy = true;
        Status = "";
        Details = "";
        try { await action(operation.Token); }
        catch (OperationCanceledException) when (operation.IsCancellationRequested) { }
        catch (Exception ex) when (ex is not OutOfMemoryException and not StackOverflowException) {
            Status = _text.Get("Project.Failed");
            Details = ex.Message;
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
