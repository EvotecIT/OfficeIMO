using OfficeIMO.Internal;

namespace OfficeIMO.Archives;

/// <summary>Enumerates a source folder into archive entries in ordinal path order.</summary>
internal static class ArchiveWriteSource {
    internal static List<ArchiveWriteEntry> FromDirectory(string sourceDirectory, bool preserveFileTimes,
        bool preserveUnixPermissions, string? archiveDirectory, bool storeSymbolicLinks, CancellationToken token,
        string? excludedFile = null) {
#if !NET6_0_OR_GREATER
        if (storeSymbolicLinks) throw new PlatformNotSupportedException("Storing symbolic links needs .NET 6 or later.");
#endif
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceDirectory);
        string root = Path.GetFullPath(sourceDirectory);
        if (!Directory.Exists(root)) throw new DirectoryNotFoundException("The source directory does not exist: " + sourceDirectory);
        var entries = new List<(string Path, ArchiveWriteEntry Entry)>();
        string prefix = string.Empty;
        if (archiveDirectory != null) {
            prefix = archiveDirectory.Replace('\\', '/').Trim('/');
            if (prefix.Length == 0) throw new ArgumentException("The archive directory must name a folder.", nameof(archiveDirectory));
            entries.Add((prefix + "/", ArchiveWriteEntry.Directory(prefix,
                preserveFileTimes ? LocalTime(Directory.GetLastWriteTimeUtc(root)) : null,
                preserveUnixPermissions ? UnixMode(root) : null)));
            prefix += "/";
        }
        var pending = new Stack<string>();
        pending.Push(root);
        while (pending.Count > 0) {
            token.ThrowIfCancellationRequested();
            string directory = pending.Pop();
            foreach (string child in Directory.EnumerateFileSystemEntries(directory)) {
                token.ThrowIfCancellationRequested();
                if (excludedFile != null && IsSameFile(child, excludedFile)) continue;
                var info = new FileInfo(child);
                string relative = prefix + child.Substring(root.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                    .Replace(Path.DirectorySeparatorChar, '/');
                DateTimeOffset? time = preserveFileTimes ? LocalTime(info.LastWriteTimeUtc) : null;
                if ((info.Attributes & FileAttributes.ReparsePoint) != 0) {
                    // A symbolic link is recorded as a link and never followed, so the walk cannot leave the source folder.
                    string? target = storeSymbolicLinks ? LinkTarget(info) : null;
                    if (target == null) throw new IOException(storeSymbolicLinks
                        ? "Archive sources must not contain reparse points other than symbolic links: " + child
                        : "Archive sources must not contain symbolic links or reparse points: " + child);
                    entries.Add((relative, ArchiveWriteEntry.SymbolicLink(relative, target.Replace(Path.DirectorySeparatorChar, '/'), time)));
                    continue;
                }
                int? mode = preserveUnixPermissions ? UnixMode(child) : null;
                if ((info.Attributes & FileAttributes.Directory) != 0) {
                    entries.Add((relative + "/", ArchiveWriteEntry.Directory(relative, time, mode)));
                    pending.Push(child);
                } else {
                    entries.Add((relative, FileEntry(child, relative, time, mode)));
                }
            }
        }
        return entries.OrderBy(item => item.Path, StringComparer.Ordinal).Select(item => item.Entry).ToList();
    }

    // The source folder can be reached through a link, and a file system can ignore case. Comparing the folders as well
    // keeps a hard link of the file in another folder. A folder that lists the file's exact name distinguishes case, so
    // another spelling beside it is a hard link of its own and stays too.
    private static bool IsSameFile(string child, string file) {
        string name = Path.GetFileName(file), childName = Path.GetFileName(child);
        if (!string.Equals(childName, name, StringComparison.OrdinalIgnoreCase)) return false;
        string folder = Path.GetDirectoryName(child)!;
        return OfficePathIdentity.AreEquivalent(folder, Path.GetDirectoryName(file)!)
            && OfficePathIdentity.AreEquivalent(child, file)
            && (string.Equals(childName, name, StringComparison.Ordinal)
                || !Directory.EnumerateFileSystemEntries(folder).Any(sibling => string.Equals(Path.GetFileName(sibling), name, StringComparison.Ordinal)));
    }

    internal static ArchiveWriteEntry FromFile(string sourceFile, bool preserveFileTimes, bool preserveUnixPermissions,
        string? archivePath) {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceFile);
        string file = Path.GetFullPath(sourceFile);
        if (!File.Exists(file)) throw new FileNotFoundException("The source file does not exist: " + sourceFile, sourceFile);
        DateTimeOffset? time = preserveFileTimes ? LocalTime(File.GetLastWriteTimeUtc(file)) : null;
        return FileEntry(file, archivePath ?? Path.GetFileName(file), time, preserveUnixPermissions ? UnixMode(file) : null);
    }

    // ZIP and CAB show the time's own clock reading in programs that know only their DOS fields, which hold local time.
    private static DateTimeOffset LocalTime(DateTime utc) => new DateTimeOffset(utc).ToLocalTime();

    private static ArchiveWriteEntry FileEntry(string file, string path, DateTimeOffset? time, int? mode) =>
        ArchiveWriteEntry.File(path, () => new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read), time, mode);

    private static int? UnixMode(string path) {
#if NET6_0_OR_GREATER
        if (!OperatingSystem.IsWindows()) return (int)File.GetUnixFileMode(path) & 0xFFF;
#endif
        return null;
    }

    private static string? LinkTarget(FileInfo info) {
#if NET6_0_OR_GREATER
        return info.LinkTarget;
#else
        return null;
#endif
    }

}
