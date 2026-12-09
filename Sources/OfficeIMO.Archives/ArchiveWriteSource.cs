namespace OfficeIMO.Archives;

/// <summary>Enumerates a source folder into archive entries in ordinal path order.</summary>
internal static class ArchiveWriteSource {
    internal static List<ArchiveWriteEntry> FromDirectory(string sourceDirectory, bool preserveFileTimes,
        bool preserveUnixExecutePermissions, string? archiveDirectory, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceDirectory);
        string root = Path.GetFullPath(sourceDirectory);
        if (!Directory.Exists(root)) throw new DirectoryNotFoundException("The source directory does not exist: " + sourceDirectory);
        var entries = new List<(string Path, ArchiveWriteEntry Entry)>();
        string prefix = string.Empty;
        if (archiveDirectory != null) {
            prefix = archiveDirectory.Replace('\\', '/').Trim('/');
            if (prefix.Length == 0) throw new ArgumentException("The archive directory must name a folder.", nameof(archiveDirectory));
            entries.Add((prefix + "/", ArchiveWriteEntry.Directory(prefix,
                preserveFileTimes ? new DateTimeOffset(Directory.GetLastWriteTimeUtc(root), TimeSpan.Zero) : null)));
            prefix += "/";
        }
        var pending = new Stack<string>();
        pending.Push(root);
        while (pending.Count > 0) {
            token.ThrowIfCancellationRequested();
            string directory = pending.Pop();
            foreach (string child in Directory.EnumerateFileSystemEntries(directory)) {
                token.ThrowIfCancellationRequested();
                var info = new FileInfo(child);
                if ((info.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("Archive sources must not contain symbolic links or reparse points: " + child);
                string relative = prefix + child.Substring(root.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                    .Replace(Path.DirectorySeparatorChar, '/');
                DateTimeOffset? time = preserveFileTimes ? new DateTimeOffset(info.LastWriteTimeUtc, TimeSpan.Zero) : null;
                if ((info.Attributes & FileAttributes.Directory) != 0) {
                    entries.Add((relative + "/", ArchiveWriteEntry.Directory(relative, time)));
                    pending.Push(child);
                } else {
                    string file = child;
                    int executeBits = 0;
#if NET6_0_OR_GREATER
                    if (preserveUnixExecutePermissions && !OperatingSystem.IsWindows())
                        executeBits = (int)File.GetUnixFileMode(file) & 0x49;
#endif
                    entries.Add((relative, ArchiveWriteEntry.File(relative,
                        () => new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read), time, executeBits)));
                }
            }
        }
        return entries.OrderBy(item => item.Path, StringComparer.Ordinal).Select(item => item.Entry).ToList();
    }

}
