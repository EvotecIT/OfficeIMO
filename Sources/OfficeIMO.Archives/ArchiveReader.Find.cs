namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    private Dictionary<string, int>? _ordinalsByPath;

    /// <summary>Finds a member by its path.</summary>
    /// <remarks>The path is compared with <see cref="ArchiveEntry.Path"/>, so <c>\</c> counts as <c>/</c> and a leading <c>./</c> is
    /// ignored. Upper and lower case differ, because one archive can hold <c>a.txt</c> and <c>A.txt</c>. A path that ends in <c>/</c>
    /// finds only a folder. Without it, a file comes before a folder of the same name.</remarks>
    /// <param name="path">The member's path, such as <c>docs/readme.txt</c>.</param>
    /// <returns>The member, or null when the archive has none with this path. Folders are only found when the archive records them.</returns>
    /// <exception cref="InvalidOperationException">Several members have this path, so choosing one would be a guess. Pick one from
    /// <see cref="Entries"/> and use its <see cref="ArchiveEntry.Ordinal"/>.</exception>
    public ArchiveEntry? FindEntry(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string key = OfficeIMO.Core.Internal.OfficeArchiveSafety.NormalizeEntryName(path);
        lock (_gate) {
            ThrowIfDisposed();
            _ordinalsByPath ??= IndexPaths();
            if (!_ordinalsByPath.TryGetValue(key, out int ordinal)
                && (key.EndsWith("/", StringComparison.Ordinal) || !_ordinalsByPath.TryGetValue(key + "/", out ordinal))) return null;
            if (ordinal == Repeated)
                throw new InvalidOperationException("Several members have the path '" + path + "'. Pick one from Entries and use its Ordinal.");
            return Entries[ordinal];
        }
    }

    private const int Repeated = -1;

    // Formats differ in whether a folder's path ends in a slash, so the index always ends it in one.
    private Dictionary<string, int> IndexPaths() {
        var ordinals = new Dictionary<string, int>(Entries.Count, StringComparer.Ordinal);
        foreach (ArchiveEntry entry in Entries) {
            string key = entry.IsDirectory && !entry.Path.EndsWith("/", StringComparison.Ordinal) ? entry.Path + "/" : entry.Path;
            ordinals[key] = ordinals.ContainsKey(key) ? Repeated : entry.Ordinal;
        }
        return ordinals;
    }
}
