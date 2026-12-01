using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal;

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
        try {
            WriteEntries(plan, staging);
            if (existingEmptyDirectory) {
                PublishToEmptyDirectory(staging, destination);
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

    private static void PublishToEmptyDirectory(string staging, string destination) {
        RequireEmptyDirectory(destination);
        string previous = OfficeFileCommit.CreateStagingPath(destination);
        OfficeFileCommit.CommitTemporaryDirectory(destination, previous);
        try {
            // Recheck the moved directory so content written during staging is retained.
            RequireEmptyDirectory(previous);
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
                OfficeTemporaryFile.CopyWindowsPermissions(previous, staging);
            } else {
                OfficeTemporaryFile.CopyUnixFileMode(previous, staging);
            }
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

    private static void WriteEntries(OneNoteNotebookSerializationPlan plan, string staging) {
        string rootPrefix = staging + Path.DirectorySeparatorChar;
        foreach (OneNoteCabinetEntry entry in plan.Entries) {
            string relative = entry.Name.Replace('/', Path.DirectorySeparatorChar);
            string path = Path.GetFullPath(Path.Combine(staging, relative));
            if (!path.StartsWith(rootPrefix, StringComparison.OrdinalIgnoreCase)) throw new IOException("A generated notebook entry escapes the destination directory.");
            string? parent = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(parent)) Directory.CreateDirectory(parent);
            using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None)) stream.Write(entry.Data, 0, entry.Data.Length);
        }
    }
}
