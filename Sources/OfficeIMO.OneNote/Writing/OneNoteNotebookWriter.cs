using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.OneNote;

/// <summary>Creates a native offline notebook directory containing <c>.onetoc2</c> and <c>.one</c> files.</summary>
public static class OneNoteNotebookWriter {
    /// <summary>
    /// Publishes a complete notebook to a new or empty directory. An existing empty directory is
    /// populated in place with its root table of contents written last. Open the notebook after this method returns.
    /// Existing files are never overwritten.
    /// </summary>
    public static void Write(OneNoteNotebook notebook, string directoryPath, OneNoteSaveOptions? options = null) =>
        OfficeReportDelivery.Complete(options, "OneNote notebook", () => WriteDirectory(notebook, directoryPath, options));

    private static void WriteDirectory(OneNoteNotebook notebook, string directoryPath, OneNoteSaveOptions? options) {
        ArgumentException.ThrowIfNullOrWhiteSpace(directoryPath);
        string destination = Path.GetFullPath(directoryPath);
        if (destination.Length > Path.GetPathRoot(destination)!.Length) {
            destination = destination.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }
        if (File.Exists(destination)) throw new IOException("The notebook directory path is occupied by a file.");
        OfficePhysicalFileIdentity? existingIdentity = null;
        if (Directory.Exists(destination)) {
            RequireEmptyDirectory(destination);
            existingIdentity = OfficePathIdentity.GetMetadata(destination, allowOpenedNameFallback: true).Identity;
        }

        OneNoteSaveOptions effective = OneNoteSaveOptions.Snapshot(options);
        OneNoteNotebookSerializationPlan plan = OneNoteNotebookSerializationPlan.Create(notebook, effective);
        if (existingIdentity.HasValue) {
            PopulateExistingDirectory(plan, destination, existingIdentity.Value);
            return;
        }

        string parent = Path.GetDirectoryName(destination) ??
            throw new ArgumentException("The notebook directory must have a parent.", nameof(directoryPath));
        string staging = OfficeTemporaryDirectory.Create(".onenote-notebook-", parent);
        try {
            foreach (OneNoteCabinetEntry entry in plan.Entries) WriteEntry(entry, staging);
            ApplyDefaultDirectoryPermissions(staging, destination);
            OfficeFileCommit.CommitTemporaryDirectory(staging, destination);
        } finally {
            if (Directory.Exists(staging)) Directory.Delete(staging, recursive: true);
        }
    }

    private static void RequireEmptyDirectory(string path) {
        if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0 || Directory.EnumerateFileSystemEntries(path).Any()) {
            throw new IOException("The destination must be a regular, empty directory or an absent path.");
        }
    }

    private static void PopulateExistingDirectory(OneNoteNotebookSerializationPlan plan, string destination,
        OfficePhysicalFileIdentity identity) {
        RequireEmptyDirectory(destination);
        var journal = new DirectoryWriteJournal(destination, identity);
        IReadOnlyList<OneNoteCabinetEntry> entries = plan.Entries;
        OneNoteCabinetEntry rootToc = entries[0]; // The serialization plan inserts each scope's TOC before its children.
        try {
            for (int i = 1; i < entries.Count; i++) WriteEntry(entries[i], destination, journal);

            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                // CreateNew avoids requiring delete or rename access on a writable Windows folder.
                // FileShare.None keeps ordinary readers from opening the file before it closes.
                journal.VerifyEntries();
                WriteEntry(rootToc, destination, journal);
                return;
            }

            // Write the root TOC under a non-TOC name, then publish it when all content is ready.
            journal.CreateDirectory(destination);
            string temporaryToc = OfficeFileCommit.CreateStagingPath(Path.Combine(destination, "notebook.tmp"));
            WriteFile(temporaryToc, rootToc.Data, journal);
            journal.VerifyEntries();
            if (!OfficeFileCommit.TryCommitCreatedUnixFileIfAbsent(temporaryToc, Path.Combine(destination, rootToc.Name))) {
                // Some Unix file systems only support exclusive file creation. All entries the
                // TOC refers to are ready, but readers may need to wait for the TOC itself to close.
                journal.RemoveLastCreatedFile(temporaryToc);
                WriteEntry(rootToc, destination, journal);
            }
        } catch (OfficeFilePublicationCleanupException) {
            // The final TOC was published. Only the cleanup of its temporary name failed.
            throw;
        } catch (Exception publicationError) {
            try {
                journal.RemoveCreatedEntries();
            } catch (Exception restorationError) {
                throw new IOException("Notebook publication failed and some entries could not be removed from '" + destination + "'.",
                    new AggregateException(publicationError, restorationError));
            }
            throw;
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

    private static void WriteEntry(OneNoteCabinetEntry entry, string root, DirectoryWriteJournal? journal = null) {
        char last = root[root.Length - 1];
        string rootPrefix = last == Path.DirectorySeparatorChar || last == Path.AltDirectorySeparatorChar
            ? root : root + Path.DirectorySeparatorChar;
        StringComparison comparison = RuntimeInformation.IsOSPlatform(OSPlatform.Windows)
            ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        string relative = entry.Name.Replace('/', Path.DirectorySeparatorChar);
        string path = Path.GetFullPath(Path.Combine(root, relative));
        if (!path.StartsWith(rootPrefix, comparison)) throw new IOException("A generated notebook entry escapes the destination directory.");
        string parent = Path.GetDirectoryName(path)!;
        if (journal == null) Directory.CreateDirectory(parent);
        else journal.CreateDirectory(parent);
        WriteFile(path, entry.Data, journal);
    }

    private static void WriteFile(string path, byte[] data, DirectoryWriteJournal? journal) {
        using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
            journal?.RecordFile(path, stream);
            stream.Write(data, 0, data.Length);
        }
    }

    private sealed class DirectoryWriteJournal {
        private readonly string _root;
        private readonly Dictionary<string, OfficePhysicalFileIdentity> _directories = new Dictionary<string, OfficePhysicalFileIdentity>(StringComparer.Ordinal);
        private readonly Stack<(string Path, OfficePhysicalFileIdentity Identity, bool IsDirectory)> _entries = new Stack<(string, OfficePhysicalFileIdentity, bool)>();

        internal DirectoryWriteJournal(string root, OfficePhysicalFileIdentity identity) {
            _root = root;
            _directories.Add(root, identity);
        }

        internal void CreateDirectory(string path) {
            if (!string.Equals(path, _root, StringComparison.Ordinal)) CreateDirectory(Path.GetDirectoryName(path)!);
            if (_directories.TryGetValue(path, out OfficePhysicalFileIdentity identity)) {
                RequireUnchanged(path, identity);
                return;
            }
            OfficeTemporaryDirectory.CreateDirectoryExclusive(path);
            identity = OfficePathIdentity.GetMetadata(path, allowOpenedNameFallback: true).Identity;
            _entries.Push((path, identity, true));
            _directories.Add(path, identity);
        }

        internal void RecordFile(string path, FileStream stream) =>
            _entries.Push((path, OfficePathIdentity.GetMetadata(path, stream.SafeFileHandle, allowOpenedNameFallback: true).Identity, false));

        internal void VerifyEntries() {
            foreach (var entry in _entries) {
                RequireUnchangedDirectory(Path.GetDirectoryName(entry.Path)!);
                RequireUnchanged(entry.Path, entry.Identity);
            }
        }

        internal void RemoveLastCreatedFile(string path) {
            var entry = _entries.Peek();
            if (entry.IsDirectory || !string.Equals(entry.Path, path, StringComparison.Ordinal)) {
                throw new InvalidOperationException("The last notebook journal entry is not the temporary TOC.");
            }
            RemoveCreatedEntry(entry);
            _entries.Pop();
        }

        internal void RemoveCreatedEntries() {
            Exception? firstFailure = null;
            while (_entries.Count > 0) {
                var entry = _entries.Pop();
                try {
                    RemoveCreatedEntry(entry);
                } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
                    firstFailure ??= error;
                }
            }
            if (firstFailure != null) throw new IOException("Could not remove every entry created by the writer.", firstFailure);
        }

        private void RemoveCreatedEntry((string Path, OfficePhysicalFileIdentity Identity, bool IsDirectory) entry) {
            RequireUnchangedDirectory(Path.GetDirectoryName(entry.Path)!);
            RequireUnchanged(entry.Path, entry.Identity);
            if (entry.IsDirectory) Directory.Delete(entry.Path, recursive: false);
            else File.Delete(entry.Path);
        }

        private void RequireUnchangedDirectory(string path) {
            if (!string.Equals(path, _root, StringComparison.Ordinal)) RequireUnchangedDirectory(Path.GetDirectoryName(path)!);
            RequireUnchanged(path, _directories[path]);
        }

        private static void RequireUnchanged(string path, OfficePhysicalFileIdentity identity) {
            if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0 || !OfficePathIdentity.AreIdentitiesEquivalent(
                OfficePathIdentity.GetMetadata(path, allowOpenedNameFallback: true).Identity, identity)) {
                throw new IOException("A notebook directory entry changed during publication.");
            }
        }
    }
}
