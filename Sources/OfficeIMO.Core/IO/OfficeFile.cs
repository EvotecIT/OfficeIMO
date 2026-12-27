using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Internal;

namespace OfficeIMO;

/// <summary>
/// Writes output files the way OfficeIMO saves do: the content goes to a temporary file next to the destination, which is published
/// in one step once it is complete, so a reader never sees a partly written file and a failed write leaves the destination unchanged.
/// </summary>
/// <remarks>
/// A replaced file keeps its permissions, creation time and attributes. <see cref="OfficeFileWriteOptions"/> sets how long to wait for a
/// file that another program has open, whether the content must reach the disk first, and who can read the file.
/// </remarks>
public static class OfficeFile {
    /// <summary>Compares paths by the file they name: case rules of the file system, relative segments and links are resolved.</summary>
    public static IEqualityComparer<string> PathComparer { get; } = new IdentityComparer();

#pragma warning disable RS0026 // The conflict policy or the options decide the overload; a call with neither uses the policy one.
    /// <summary>Writes a file from a stream writer.</summary>
    /// <param name="path">Destination file. Its folder is created when it is missing.</param>
    /// <param name="write">Writes the complete content to the stream it is given.</param>
    /// <param name="fileConflict">What to do when <paramref name="path"/> exists.</param>
    /// <param name="cancellationToken">Checked before the file is published and while waiting for another program to close it.</param>
    /// <returns>The full path written: <paramref name="path"/>, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.</returns>
    /// <exception cref="OfficeFileInUseException">Another program kept the destination open.</exception>
    public static string Write(string path, Action<Stream> write, OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Replace,
        CancellationToken cancellationToken = default) =>
        Write(path, write, new OfficeFileWriteOptions { FileConflict = fileConflict }, cancellationToken);

    /// <summary>Writes a file from a stream writer, with control over waiting, durability and permissions.</summary>
    /// <param name="path">Destination file. Its folder is created when it is missing.</param>
    /// <param name="write">Writes the complete content to the stream it is given.</param>
    /// <param name="options">How the file is written and published. Null uses the defaults.</param>
    /// <param name="cancellationToken">Checked before the file is published and while waiting for another program to close it.</param>
    /// <returns>The full path written: <paramref name="path"/>, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.</returns>
    /// <exception cref="OfficeFileInUseException">Another program kept the destination open for longer than <see cref="OfficeFileWriteOptions.LockTimeout"/>.</exception>
    public static string Write(string path, Action<Stream> write, OfficeFileWriteOptions? options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(write);
        var file = new StagedFile(path, options);
        cancellationToken.ThrowIfCancellationRequested();
        try {
            using (FileStream stream = file.Create(FileOptions.None)) {
                write(stream);
                cancellationToken.ThrowIfCancellationRequested();
                file.Complete(stream);
            }
            if (file.Renames) return file.PublishRenamed(cancellationToken);
            OfficeFileCommit.Commit(file.StagingPath, file.Path, file.Settings, cancellationToken);
            return file.Path;
        } finally {
            OfficeFileCommit.DeleteIfExists(file.StagingPath);
        }
    }

    /// <summary>Writes a file from an asynchronous stream writer.</summary>
    /// <param name="path">Destination file. Its folder is created when it is missing.</param>
    /// <param name="write">Writes the complete content to the stream it is given.</param>
    /// <param name="fileConflict">What to do when <paramref name="path"/> exists.</param>
    /// <param name="cancellationToken">Passed to <paramref name="write"/>, and checked before the file is published and while waiting for another program to close it.</param>
    /// <returns>The full path written: <paramref name="path"/>, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.</returns>
    /// <exception cref="OfficeFileInUseException">Another program kept the destination open.</exception>
    public static Task<string> WriteAsync(string path, Func<Stream, CancellationToken, Task> write,
        OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Replace, CancellationToken cancellationToken = default) =>
        WriteAsync(path, write, new OfficeFileWriteOptions { FileConflict = fileConflict }, cancellationToken);

    /// <summary>Writes a file from an asynchronous stream writer, with control over waiting, durability and permissions.</summary>
    /// <param name="path">Destination file. Its folder is created when it is missing.</param>
    /// <param name="write">Writes the complete content to the stream it is given.</param>
    /// <param name="options">How the file is written and published. Null uses the defaults.</param>
    /// <param name="cancellationToken">Passed to <paramref name="write"/>, and checked before the file is published and while waiting for another program to close it.</param>
    /// <returns>The full path written: <paramref name="path"/>, or the first free numbered name for <see cref="OfficeFileConflictPolicy.Rename"/>.</returns>
    /// <exception cref="OfficeFileInUseException">Another program kept the destination open for longer than <see cref="OfficeFileWriteOptions.LockTimeout"/>.</exception>
    public static async Task<string> WriteAsync(string path, Func<Stream, CancellationToken, Task> write, OfficeFileWriteOptions? options,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(write);
        var file = new StagedFile(path, options);
        cancellationToken.ThrowIfCancellationRequested();
        try {
            using (FileStream stream = file.Create(FileOptions.Asynchronous)) {
                await write(stream, cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                if (stream.CanWrite) await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
                file.Complete(stream);
            }
            if (file.Renames) return file.PublishRenamed(cancellationToken);
            await OfficeFileCommit.CommitAsync(file.StagingPath, file.Path, file.Settings, cancellationToken).ConfigureAwait(false);
            return file.Path;
        } finally {
            OfficeFileCommit.DeleteIfExists(file.StagingPath);
        }
    }
#pragma warning restore RS0026

    /// <summary>Writes text as UTF-8 without a byte order mark. Use <see cref="Write(string, Action{Stream}, OfficeFileWriteOptions?, CancellationToken)"/> for another encoding.</summary>
    /// <param name="path">Destination file. Its folder is created when it is missing.</param>
    /// <param name="text">The complete content.</param>
    /// <param name="options">How the file is written and published. Null uses the defaults.</param>
    /// <param name="cancellationToken">Checked before the file is published and while waiting for another program to close it.</param>
    /// <returns>The full path written.</returns>
    /// <exception cref="OfficeFileInUseException">Another program kept the destination open for longer than <see cref="OfficeFileWriteOptions.LockTimeout"/>.</exception>
    public static string WriteAllText(string path, string text, OfficeFileWriteOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteAllBytes(path, Encode(text), options, cancellationToken);

    /// <summary>Asynchronously writes text as UTF-8 without a byte order mark.</summary>
    /// <param name="path">Destination file. Its folder is created when it is missing.</param>
    /// <param name="text">The complete content.</param>
    /// <param name="options">How the file is written and published. Null uses the defaults.</param>
    /// <param name="cancellationToken">Checked before the file is published and while waiting for another program to close it.</param>
    /// <returns>The full path written.</returns>
    /// <exception cref="OfficeFileInUseException">Another program kept the destination open for longer than <see cref="OfficeFileWriteOptions.LockTimeout"/>.</exception>
    public static Task<string> WriteAllTextAsync(string path, string text, OfficeFileWriteOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteAllBytesAsync(path, Encode(text), options, cancellationToken);

    /// <summary>Writes a file from bytes.</summary>
    /// <param name="path">Destination file. Its folder is created when it is missing.</param>
    /// <param name="bytes">The complete content.</param>
    /// <param name="options">How the file is written and published. Null uses the defaults.</param>
    /// <param name="cancellationToken">Checked before the file is published and while waiting for another program to close it.</param>
    /// <returns>The full path written.</returns>
    /// <exception cref="OfficeFileInUseException">Another program kept the destination open for longer than <see cref="OfficeFileWriteOptions.LockTimeout"/>.</exception>
    public static string WriteAllBytes(string path, byte[] bytes, OfficeFileWriteOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        return Write(path, stream => stream.Write(bytes, 0, bytes.Length), options, cancellationToken);
    }

    /// <summary>Asynchronously writes a file from bytes.</summary>
    /// <param name="path">Destination file. Its folder is created when it is missing.</param>
    /// <param name="bytes">The complete content.</param>
    /// <param name="options">How the file is written and published. Null uses the defaults.</param>
    /// <param name="cancellationToken">Checked before the file is published and while waiting for another program to close it.</param>
    /// <returns>The full path written.</returns>
    /// <exception cref="OfficeFileInUseException">Another program kept the destination open for longer than <see cref="OfficeFileWriteOptions.LockTimeout"/>.</exception>
    public static Task<string> WriteAllBytesAsync(string path, byte[] bytes, OfficeFileWriteOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        return WriteAsync(path, (stream, token) => stream.WriteAsync(bytes, 0, bytes.Length, token), options, cancellationToken);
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

#pragma warning disable RS0026 // The overloads differ by where the content comes from, and the only optional value is the same token.
    /// <summary>Reads a whole file, up to a size limit.</summary>
    /// <remarks>The limit also holds for a file that grows while it is read, and other programs can replace the file meanwhile.</remarks>
    /// <param name="path">The file to read.</param>
    /// <param name="maxBytes">The largest accepted size, in bytes.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    /// <returns>The content.</returns>
    /// <exception cref="OfficeLimitExceededException">The file is larger than <paramref name="maxBytes"/>.</exception>
    public static byte[] ReadAllBytes(string path, long maxBytes, CancellationToken cancellationToken = default) {
        using FileStream stream = OpenForRead(path, maxBytes, asynchronous: false);
        return ReadAllBytes(stream, maxBytes, cancellationToken);
    }

    /// <summary>Reads a stream from its current position to the end, up to a size limit, and leaves it open.</summary>
    /// <param name="stream">The stream to read, such as a network response or an archive entry.</param>
    /// <param name="maxBytes">The largest accepted size, in bytes.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    /// <returns>The content.</returns>
    /// <exception cref="OfficeLimitExceededException">The stream holds more than <paramref name="maxBytes"/>. No more than one byte over the limit is read.</exception>
    public static byte[] ReadAllBytes(Stream stream, long maxBytes, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
        return OfficeInvalidFile.ReadLimited(ReadLimitOwner, () => OfficeStreamReader.ReadRemainingBytes(stream, cancellationToken, maxBytes), nameof(maxBytes));
    }

    /// <inheritdoc cref="ReadAllBytes(string, long, CancellationToken)"/>
    public static async Task<byte[]> ReadAllBytesAsync(string path, long maxBytes, CancellationToken cancellationToken = default) {
        using FileStream stream = OpenForRead(path, maxBytes, asynchronous: true);
        return await ReadAllBytesAsync(stream, maxBytes, cancellationToken).ConfigureAwait(false);
    }

    /// <inheritdoc cref="ReadAllBytes(Stream, long, CancellationToken)"/>
    public static async Task<byte[]> ReadAllBytesAsync(Stream stream, long maxBytes, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
        return await OfficeInvalidFile.ReadLimitedAsync(ReadLimitOwner,
            () => OfficeStreamReader.ReadRemainingBytesAsync(stream, cancellationToken, maxBytes), nameof(maxBytes)).ConfigureAwait(false);
    }
#pragma warning restore RS0026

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

    /// <summary>Whether <paramref name="path"/> is <paramref name="folder"/> or inside it, for example before opening a path that a document names.</summary>
    /// <remarks>
    /// Links are followed, so a link inside the folder that points elsewhere is outside, and neither path has to exist. Android and
    /// browsers can't follow links, so only the full paths are compared there.
    /// </remarks>
    /// <param name="path">The path to check. A relative path starts at the current directory, not at <paramref name="folder"/>.</param>
    /// <param name="folder">The folder that must contain it.</param>
    /// <exception cref="IOException">A link in one of the paths can't be followed, so the answer isn't known.</exception>
    public static bool IsSameOrInside(string path, string folder) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(folder);
        if (OfficePathIdentity.SupportsPhysicalIdentity) return OfficePathIdentity.IsSameOrDescendant(path, folder);
        string root = OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(Path.GetFullPath(folder));
        string full = OfficeRuntimeCompatibility.TrimEndingDirectorySeparator(Path.GetFullPath(path));
        return full == root || full.StartsWith(root.TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar, StringComparison.Ordinal);
    }

    private const string ReadLimitOwner = "file";

    private static FileStream OpenForRead(string path, long maxBytes, bool asynchronous) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete, 4096,
            FileOptions.SequentialScan | (asynchronous ? FileOptions.Asynchronous : FileOptions.None));
    }

    private static byte[] Encode(string text) {
        ArgumentNullException.ThrowIfNull(text);
        return new UTF8Encoding(encoderShouldEmitUTF8Identifier: false).GetBytes(text);
    }

    // One write, from its temporary file to the point where it is ready to publish. The options are read once, so changing
    // them during an asynchronous write has no effect on it.
    private sealed class StagedFile {
        private readonly bool _flushToDisk;

        internal StagedFile(string path, OfficeFileWriteOptions? options) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            options ??= new OfficeFileWriteOptions();
            if (options.LockTimeout < TimeSpan.Zero && options.LockTimeout != Timeout.InfiniteTimeSpan)
                throw new ArgumentOutOfRangeException(nameof(options), options.LockTimeout, "LockTimeout can't be negative. Use Timeout.InfiniteTimeSpan to wait without a limit.");
            Path = System.IO.Path.GetFullPath(path);
            Renames = options.FileConflict == OfficeFileConflictPolicy.Rename;
            _flushToDisk = options.FlushToDisk;
            Settings = new OfficeFileCommit.CommitSettings {
                ConflictPolicy = Renames ? OfficeFileCommit.ConflictPolicy.FailIfExists : ToCommitPolicy(options.FileConflict),
                LockTimeout = options.LockTimeout,
                OwnerOnly = options.OwnerOnly
            };
        }

        internal string Path { get; }
        internal string StagingPath { get; private set; } = string.Empty;
        internal bool Renames { get; }
        internal OfficeFileCommit.CommitSettings Settings { get; }

        internal FileStream Create(FileOptions options) {
            FileStream stream = OfficeFileCommit.CreateTemporaryFile(Path, options, out string stagingPath);
            StagingPath = stagingPath;
            if (Settings.OwnerOnly && !OfficeTemporaryFile.IsOwnerOnly(stagingPath)) {
                stream.Dispose();
                throw new IOException($"'{Path}' can't be limited to its owner, because the file system it is on doesn't support permissions.");
            }
            return stream;
        }

        // A writer such as StreamWriter can close the stream when it is done, which is fine.
        internal void Complete(FileStream stream) {
            if (stream.CanWrite) {
                stream.Flush(_flushToDisk);
            } else if (_flushToDisk) {
                using var written = new FileStream(StagingPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                written.Flush(flushToDisk: true);
            }
        }

        internal string PublishRenamed(CancellationToken cancellationToken) =>
            OfficeImageExportPath.CommitRenamed(Path, StagingPath, cancellationToken, Settings.OwnerOnly);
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
