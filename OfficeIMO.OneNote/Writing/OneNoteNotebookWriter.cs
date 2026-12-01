using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates a native offline notebook directory containing <c>.onetoc2</c> and <c>.one</c> files.</summary>
public static class OneNoteNotebookWriter {
    /// <summary>
    /// Publishes a complete notebook to a new or empty directory. Existing files are never overwritten.
    /// </summary>
    public static void Write(OneNoteNotebook notebook, string directoryPath, OneNoteSaveOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(directoryPath);
        string destination = Path.GetFullPath(directoryPath);
        if (destination.Length > Path.GetPathRoot(destination)!.Length) {
            destination = destination.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }
        string parent = Path.GetDirectoryName(destination) ??
            throw new ArgumentException("The notebook directory must have a parent.", nameof(directoryPath));
        if (File.Exists(destination)) throw new IOException("The notebook directory path is occupied by a file.");
        bool existingEmptyDirectory = Directory.Exists(destination);
        if (existingEmptyDirectory) RequireEmptyDirectory(destination);

        OneNoteSaveOptions effective = options ?? new OneNoteSaveOptions();
        OneNoteNotebookSerializationPlan plan = OneNoteNotebookSerializationPlan.Create(notebook, effective);
        string staging = OfficeTemporaryDirectory.Create(".onenote-notebook-", parent);
        if (existingEmptyDirectory && !RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
            PopulateExistingUnixDirectory(plan, staging, destination);
            return;
        }

        try {
            if (existingEmptyDirectory) {
                RequireEmptyDirectory(destination);
                OfficeTemporaryFile.CopyWindowsPermissions(destination, staging, requireExistingSource: true);
            }
            WriteEntries(plan, staging);
            if (existingEmptyDirectory) {
                PublishToEmptyWindowsDirectory(staging, destination);
            } else {
                ApplyDefaultDirectoryPermissions(staging, destination);
                OfficeFileCommit.CommitTemporaryDirectory(staging, destination);
            }
        } finally {
            if (Directory.Exists(staging)) Directory.Delete(staging, recursive: true);
        }
    }

    private static void RequireEmptyDirectory(string path) {
        if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0 || Directory.EnumerateFileSystemEntries(path).Any()) {
            throw new IOException("The destination must be a regular, empty directory or an absent path.");
        }
    }

    private static void PublishToEmptyWindowsDirectory(string staging, string destination) {
        RequireEmptyDirectory(destination);
        string previous = OfficeFileCommit.CreateStagingPath(destination);
        OfficeFileCommit.CommitTemporaryDirectory(destination, previous);
        try {
            // Recheck the moved directory so content written during staging is retained.
            RequireEmptyDirectory(previous);
            OfficeTemporaryFile.CopyWindowsPermissions(previous, staging, requireExistingSource: true);
            OfficeFileCommit.CommitTemporaryDirectory(staging, destination);
        } catch (Exception publicationError) {
            try {
                OfficeFileCommit.CommitTemporaryDirectory(previous, destination);
            } catch (Exception restorationError) {
                throw new IOException("Notebook publication failed and the original directory was retained at '" + previous + "'.",
                    new AggregateException(publicationError, restorationError));
            }
            throw;
        }
        try {
            Directory.Delete(previous, recursive: false);
        } catch (Exception cleanupError) when (cleanupError is IOException or UnauthorizedAccessException) {
            throw new IOException("The notebook was published and the previous directory remains at '" + previous + "'.", cleanupError);
        }
    }

    private static void PopulateExistingUnixDirectory(OneNoteNotebookSerializationPlan plan, string staging, string destination) {
        // Keep the existing inode, including its owner, group, mode and default ACLs.
        // The private parent keeps the notebook out of view until every entry has been written.
        string heldDirectory = Path.Combine(staging, "notebook");
        bool holdsOriginal = false;
        try {
            RequireEmptyDirectory(destination);
            var journal = new UnixDirectoryWriteJournal(heldDirectory, OfficePathIdentity.GetMetadata(destination).Identity);
            OfficeFileCommit.CommitTemporaryDirectory(destination, heldDirectory);
            holdsOriginal = true;
            try {
                RequireEmptyDirectory(heldDirectory);
                WriteEntries(plan, heldDirectory, journal);
                journal.VerifyEntries();
                OfficeFileCommit.CommitTemporaryDirectory(heldDirectory, destination);
                holdsOriginal = false;
            } catch (Exception publicationError) {
                try {
                    journal.RemoveCreatedEntries();
                    OfficeFileCommit.CommitTemporaryDirectory(heldDirectory, destination);
                    holdsOriginal = false;
                } catch (Exception restorationError) {
                    throw new IOException("Notebook publication failed and the original directory was retained at '" + heldDirectory + "'.",
                        new AggregateException(publicationError, restorationError));
                }
                throw;
            }
        } finally {
            if (!holdsOriginal) {
                // A failed cleanup of the empty holding directory does not change the publication result.
                try { Directory.Delete(staging, recursive: false); }
                catch (Exception error) when (error is IOException or UnauthorizedAccessException) { }
            }
        }
    }

    private static void ApplyDefaultDirectoryPermissions(string staging, string destination) {
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return;
        // An empty sibling created normally captures the parent and umask rules without exposing staging content.
        string probe = OfficeFileCommit.CreateStagingPath(destination);
        Directory.CreateDirectory(probe);
        try {
            OfficeTemporaryFile.CopyUnixFileMode(probe, staging);
        } finally {
            Directory.Delete(probe, recursive: false);
        }
    }

    private static void WriteEntries(OneNoteNotebookSerializationPlan plan, string staging, UnixDirectoryWriteJournal? journal = null) {
        string rootPrefix = staging + Path.DirectorySeparatorChar;
        StringComparison comparison = RuntimeInformation.IsOSPlatform(OSPlatform.Windows)
            ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        foreach (OneNoteCabinetEntry entry in plan.Entries) {
            string relative = entry.Name.Replace('/', Path.DirectorySeparatorChar);
            string path = Path.GetFullPath(Path.Combine(staging, relative));
            if (!path.StartsWith(rootPrefix, comparison)) throw new IOException("A generated notebook entry escapes the destination directory.");
            string parent = Path.GetDirectoryName(path)!;
            if (journal == null) Directory.CreateDirectory(parent);
            else journal.CreateDirectory(parent);
            using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                journal?.RecordFile(path, stream);
                stream.Write(entry.Data, 0, entry.Data.Length);
            }
        }
    }

    private sealed class UnixDirectoryWriteJournal {
        private readonly string _root;
        private readonly Dictionary<string, OfficePhysicalFileIdentity> _directories = new Dictionary<string, OfficePhysicalFileIdentity>(StringComparer.Ordinal);
        private readonly Stack<(string Path, OfficePhysicalFileIdentity Identity, bool IsDirectory)> _entries = new Stack<(string, OfficePhysicalFileIdentity, bool)>();

        internal UnixDirectoryWriteJournal(string root, OfficePhysicalFileIdentity identity) {
            _root = root;
            _directories.Add(root, identity);
        }

        internal void CreateDirectory(string path) {
            if (!string.Equals(path, _root, StringComparison.Ordinal)) CreateDirectory(Path.GetDirectoryName(path)!);
            if (_directories.TryGetValue(path, out OfficePhysicalFileIdentity identity)) {
                RequireUnchanged(path, identity);
                return;
            }
            OfficeTemporaryDirectory.CreateUnixDirectoryExclusive(path);
            identity = OfficePathIdentity.GetMetadata(path).Identity;
            _entries.Push((path, identity, true));
            _directories.Add(path, identity);
        }

        internal void RecordFile(string path, FileStream stream) =>
            _entries.Push((path, OfficePathIdentity.GetMetadata(path, stream.SafeFileHandle).Identity, false));

        internal void VerifyEntries() {
            foreach (var entry in _entries) {
                RequireUnchangedDirectory(Path.GetDirectoryName(entry.Path)!);
                RequireUnchanged(entry.Path, entry.Identity);
            }
        }

        internal void RemoveCreatedEntries() {
            while (_entries.Count > 0) {
                var entry = _entries.Pop();
                RequireUnchangedDirectory(Path.GetDirectoryName(entry.Path)!);
                RequireUnchanged(entry.Path, entry.Identity);
                if (entry.IsDirectory) Directory.Delete(entry.Path, recursive: false);
                else File.Delete(entry.Path);
            }
        }

        private void RequireUnchangedDirectory(string path) {
            if (!string.Equals(path, _root, StringComparison.Ordinal)) RequireUnchangedDirectory(Path.GetDirectoryName(path)!);
            RequireUnchanged(path, _directories[path]);
        }

        private static void RequireUnchanged(string path, OfficePhysicalFileIdentity identity) {
            if (OfficePathIdentity.TryReadLinkTarget(path, out _) || !OfficePathIdentity.GetMetadata(path).Identity.Equals(identity)) {
                throw new IOException("A notebook staging entry changed during publication.");
            }
        }
    }
}
