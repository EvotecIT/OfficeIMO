namespace OfficeIMO.Core.Internal;

/// <summary>
/// The files a save writes beside its main file, such as a stylesheet or images. Until <see cref="Keep"/>, disposing puts the
/// replaced files back and removes the new ones, so a save that fails or is canceled leaves the old document as it was.
/// </summary>
internal sealed class OfficeCompanionFiles : IDisposable {
    private readonly List<(string Path, string? Previous)> _written = new();

    /// <summary>Runs <paramref name="write"/>, which writes the whole file at <paramref name="path"/> or fails without changing it.</summary>
    internal void Write(string path, Action write) {
        string? previous = BackUp(path);
        try { write(); } catch { OfficeFileCommit.DeleteIfExists(previous); throw; }
        _written.Add((path, previous));
    }

    /// <inheritdoc cref="Write"/>
    internal async Task WriteAsync(string path, Func<Task> write) {
        string? previous = BackUp(path);
        try { await write().ConfigureAwait(false); } catch { OfficeFileCommit.DeleteIfExists(previous); throw; }
        _written.Add((path, previous));
    }

    /// <summary>Accepts the files once the main file is written.</summary>
    internal void Keep() {
        foreach (var (_, previous) in _written) OfficeFileCommit.DeleteIfExists(previous);
        _written.Clear();
    }

    public void Dispose() {
        for (int index = _written.Count - 1; index >= 0; index--) {
            var (path, previous) = _written[index];
            // The failure that led here is the one to report. A copy that can't be put back stays beside the file.
            try {
                if (previous == null) OfficeFileCommit.DeleteIfExists(path);
                else OfficeFileCommit.CommitTemporaryFile(previous, path);
            } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        _written.Clear();
    }

    private static string? BackUp(string path) {
        if (!File.Exists(path)) return null;
        string previous = string.Empty;
        try {
            using FileStream input = File.OpenRead(path);
            using FileStream output = OfficeFileCommit.CreateTemporaryFile(path, FileOptions.None, out previous);
            input.CopyTo(output);
            return previous;
        } catch { OfficeFileCommit.DeleteIfExists(previous); throw; }
    }
}
