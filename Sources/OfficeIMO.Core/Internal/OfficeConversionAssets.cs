namespace OfficeIMO.Core.Internal;

/// <summary>Defers conversion sidecars until their owner accepts the completed report.</summary>
internal sealed class OfficeConversionAssets : IDisposable {
    private static readonly AsyncLocal<OfficeConversionAssets?> Current = new();
    private readonly OfficeConversionAssets? _parent;
    private readonly List<Asset> _assets = new();
    private readonly List<string> _directories = new();
    private readonly OfficeCompanionFiles _published = new();
    private readonly CancellationToken _token;
    private bool _completed;

    internal OfficeConversionAssets(CancellationToken token) {
        _token = token;
        _parent = Current.Value;
        Current.Value = this;
    }

    internal IReadOnlyList<Asset> Pending => _assets;

    internal static void WriteFile(string path, Action<Stream> write) {
        OfficeConversionAssets? scope = Current.Value;
        if (scope == null) { OfficeFileCommit.Write(path, write); return; }
        scope._token.ThrowIfCancellationRequested();
        if (scope._directories.Count == 0) scope._directories.Add(OfficeTemporaryDirectory.Create("officeimo-conversion-assets-"));
        string staged = Path.Combine(scope._directories[0], Guid.NewGuid().ToString("N"));
        using (var stream = new FileStream(staged, FileMode.CreateNew, FileAccess.Write, FileShare.None)) write(stream);
        scope._assets.Add(new Asset(Path.GetFullPath(path), staged));
    }

    /// <summary>
    /// Refuses the conversion before anything is written when the policy protects a sidecar that already exists, or when the
    /// sidecars and the <paramref name="mainBytes"/> of the main output together exceed the output limit.
    /// </summary>
    internal void Check(OfficeOutputOptions options, Func<long> mainBytes) {
        if (_assets.Count == 0) return;
        CheckTotal(options, mainBytes());
        // A nested conversion still keeps its own limit; the outer conversion checks the conflict policy and its own limit.
        if (_parent != null) return;
        OfficeFileConflictPolicy policy = options.FileConflict;
        if (policy == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("FileConflict = Rename gives a new name to the converted file only, and this conversion also writes separate image files. Embed the images, or use Replace or Fail.",
                nameof(OfficeOutputOptions.FileConflict));
        foreach (Asset asset in _assets) OfficeFileCommit.ForSave(policy, nameof(OfficeOutputOptions.FileConflict), asset.TargetPath);
    }

    /// <summary>Throws when the main output and the sidecars together exceed the output limit.</summary>
    internal void CheckTotal(OfficeOutputOptions options, long mainBytes) {
        long total = mainBytes;
        foreach (Asset asset in _assets) total += new FileInfo(asset.StagedPath).Length;
        OfficeBoundedDocumentSave.EnsureWithinLimit(total, options);
    }

    /// <summary>Writes the sidecars of a conversion that writes no main file.</summary>
    internal void Complete(OfficeFileConflictPolicy policy = OfficeFileConflictPolicy.Replace) {
        Publish(policy);
        Accept();
    }

    /// <summary>Keeps the published sidecars. Call it once the main output is written; without it, disposing brings the old files back.</summary>
    internal void Accept() => _published.Keep();

    /// <summary>Writes the sidecars before the main output, so a sidecar that can't be written leaves the old main output alone.</summary>
    internal void Publish(OfficeFileConflictPolicy policy) {
        if (TransferToParent()) return;
        if (_assets.Count == 0) { _completed = true; return; }
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(policy, nameof(OfficeOutputOptions.FileConflict));
        foreach (Asset asset in _assets) {
            _published.Write(asset.TargetPath, () => OfficeFileCommit.Write(asset.TargetPath, output => {
                using var input = File.OpenRead(asset.StagedPath);
                input.CopyTo(output);
            }, conflict));
        }
        _completed = true;
    }

    /// <inheritdoc cref="Publish"/>
    internal async Task PublishAsync(Func<Asset, CancellationToken, Task> publish) {
        _token.ThrowIfCancellationRequested();
        if (TransferToParent()) return;
        foreach (Asset asset in _assets) {
            _token.ThrowIfCancellationRequested();
            await _published.WriteAsync(asset.TargetPath, () => publish(asset, _token)).ConfigureAwait(false);
        }
        _completed = true;
    }

    private bool TransferToParent() {
        if (_completed) throw new InvalidOperationException("Conversion assets have already been accepted.");
        if (_parent == null) return false;
        _parent._assets.AddRange(_assets);
        _parent._directories.AddRange(_directories);
        _directories.Clear();
        _completed = true;
        return true;
    }

    public void Dispose() {
        Current.Value = _parent;
        _published.Dispose();
        foreach (string directory in _directories) Directory.Delete(directory, recursive: true);
    }

    internal sealed class Asset {
        internal Asset(string targetPath, string stagedPath) { TargetPath = targetPath; StagedPath = stagedPath; }
        internal string TargetPath { get; }
        internal string StagedPath { get; }
    }
}
