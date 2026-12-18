using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Internal;

namespace OfficeIMO;

/// <summary>
/// Writes output files the way OfficeIMO saves do: the content goes to a temporary file next to the destination, which is published
/// in one step once it is complete, so a reader never sees a partly written file and a failed write leaves the destination unchanged.
/// </summary>
public static class OfficeFile {
    /// <summary>Compares paths by the file they name: case rules of the file system, relative segments and links are resolved.</summary>
    public static IEqualityComparer<string> PathComparer { get; } = new IdentityComparer();

    /// <summary>Writes a file from a stream writer.</summary>
    /// <param name="path">Destination file.</param>
    /// <param name="write">Writes the complete content to the stream it is given.</param>
    /// <param name="fileConflict">What to do when <paramref name="path"/> exists.</param>
    /// <param name="cancellationToken">Checked before the file is published.</param>
    /// <returns>The full path written: <paramref name="path"/>, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.</returns>
    public static string Write(string path, Action<Stream> write, OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Replace,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(write);
        string full = Path.GetFullPath(path);
        if (fileConflict != OfficeFileConflictPolicy.Rename) {
            OfficeFileCommit.WriteAtomically(full, write, cancellationToken, ToCommitPolicy(fileConflict));
            return full;
        }
        string staged = string.Empty;
        try {
            using (FileStream stream = OfficeFileCommit.CreateTemporaryFile(full, FileOptions.None, out staged)) write(stream);
        } catch {
            OfficeFileCommit.DeleteIfExists(staged);
            throw;
        }
        return OfficeImageExportPath.CommitRenamed(full, staged, cancellationToken);
    }

    /// <summary>Writes a file from an asynchronous stream writer.</summary>
    /// <param name="path">Destination file.</param>
    /// <param name="write">Writes the complete content to the stream it is given.</param>
    /// <param name="fileConflict">What to do when <paramref name="path"/> exists.</param>
    /// <param name="cancellationToken">Passed to <paramref name="write"/> and checked before the file is published.</param>
    /// <returns>The full path written: <paramref name="path"/>, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.</returns>
    public static async Task<string> WriteAsync(string path, Func<Stream, CancellationToken, Task> write,
        OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Replace, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(write);
        string full = Path.GetFullPath(path);
        if (fileConflict != OfficeFileConflictPolicy.Rename) {
            await OfficeFileCommit.WriteAtomicallyAsync(full, write, cancellationToken, ToCommitPolicy(fileConflict)).ConfigureAwait(false);
            return full;
        }
        string staged = string.Empty;
        try {
            using (FileStream stream = OfficeFileCommit.CreateTemporaryFile(full, FileOptions.Asynchronous, out staged))
                await write(stream, cancellationToken).ConfigureAwait(false);
        } catch {
            OfficeFileCommit.DeleteIfExists(staged);
            throw;
        }
        return OfficeImageExportPath.CommitRenamed(full, staged, cancellationToken);
    }

    /// <summary>Writes a file through a writer that takes a path, such as a document's <c>Save(path)</c>.</summary>
    /// <param name="path">Destination file.</param>
    /// <param name="write">Writes the complete file to the temporary path it is given, next to <paramref name="path"/>.</param>
    /// <param name="fileConflict">What to do when <paramref name="path"/> exists.</param>
    /// <returns>The full path written: <paramref name="path"/>, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.</returns>
    public static string WriteViaPath(string path, Action<string> write, OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Replace) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(write);
        string full = Path.GetFullPath(path);
        OfficeFileCommit.EnsureTargetDirectory(full);
        string staged = OfficeFileCommit.CreateStagingPath(full);
        try {
            write(staged);
            if (!File.Exists(staged)) throw new IOException("The writer did not create the file '" + staged + "'.");
            return Publish(staged, full, fileConflict);
        } finally {
            OfficeFileCommit.DeleteIfExists(staged);
        }
    }

    /// <summary>Publishes a complete file written elsewhere in the destination folder, replacing nothing until it is in place.</summary>
    /// <param name="completedPath">The finished file. It is moved, so it no longer exists after a successful call.</param>
    /// <param name="path">Destination file, in the same folder as <paramref name="completedPath"/>.</param>
    /// <param name="fileConflict">What to do when <paramref name="path"/> exists.</param>
    /// <returns>The full path written: <paramref name="path"/>, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.</returns>
    public static string Publish(string completedPath, string path, OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Replace) {
        ArgumentException.ThrowIfNullOrWhiteSpace(completedPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string full = Path.GetFullPath(path);
        if (fileConflict == OfficeFileConflictPolicy.Rename) return OfficeImageExportPath.CommitRenamed(full, completedPath, CancellationToken.None);
        OfficeFileCommit.CommitTemporaryFileAtomically(completedPath, full, ToCommitPolicy(fileConflict));
        return full;
    }

    /// <summary>
    /// Turns a name taken from document content, such as an attachment or sheet name, into a file name that is valid on Windows, macOS
    /// and Linux: path separators and invalid characters become underscores, trailing dots and spaces go, the length is bounded and
    /// reserved device names such as <c>CON</c> get a leading underscore. Path parts are kept as characters, never as folders.
    /// </summary>
    /// <param name="name">The untrusted name.</param>
    /// <param name="maxLength">The longest result, in characters.</param>
    /// <returns>The safe name. It is empty when nothing usable remains, so callers choose their own fallback.</returns>
    public static string ToSafeFileName(string name, int maxLength = 120) => OfficePortableFileName.SanitizeBaseName(name, maxLength);

    /// <summary>Whether two paths name the same file or folder.</summary>
    public static bool IsSamePath(string path, string otherPath) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(otherPath);
        return OfficePathIdentity.AreEquivalent(path, otherPath);
    }

    /// <summary>Whether <paramref name="path"/> is <paramref name="folder"/> or inside it.</summary>
    public static bool IsSameOrInside(string path, string folder) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(folder);
        return OfficePathIdentity.IsSameOrDescendant(path, folder);
    }

    private static OfficeFileCommit.ConflictPolicy ToCommitPolicy(OfficeFileConflictPolicy policy) => policy switch {
        OfficeFileConflictPolicy.Replace => OfficeFileCommit.ConflictPolicy.Replace,
        OfficeFileConflictPolicy.Fail => OfficeFileCommit.ConflictPolicy.FailIfExists,
        _ => throw new ArgumentOutOfRangeException(nameof(policy), policy, "File conflict policy is not supported.")
    };

    private sealed class IdentityComparer : IEqualityComparer<string> {
        public bool Equals(string? x, string? y) => x == null || y == null ? x == y
            : string.Equals(OfficePathIdentity.GetPathIdentityKey(x), OfficePathIdentity.GetPathIdentityKey(y), StringComparison.Ordinal);
        public int GetHashCode(string obj) => StringComparer.Ordinal.GetHashCode(OfficePathIdentity.GetPathIdentityKey(obj));
    }
}
