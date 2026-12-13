namespace OfficeIMO.Core.Internal;

/// <summary>
/// Writes a converted document within the call's output byte limit and file-conflict policy. The document is serialized
/// into a bounded buffer first, so an output over the limit never reaches the destination. Stream saves replace the
/// contents of a seekable stream and rewind it, like the document savers they wrap.
/// </summary>
internal static class OfficeBoundedDocumentSave {
    internal static void ToPath(string path, Action<Stream> save, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        using OfficeBoundedMemoryStream buffer = Serialize(save, options);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeFileCommit.Write(path, buffer.WriteTo, cancellationToken, policy);
    }

    internal static void ToStream(Stream destination, Action<Stream> save, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        using OfficeBoundedMemoryStream buffer = Serialize(save, options);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeStreamWriter.Write(destination, buffer.WriteTo);
    }

    internal static async Task ToPathAsync(string path, Action<Stream> save, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        using OfficeBoundedMemoryStream buffer = Serialize(save, options);
        cancellationToken.ThrowIfCancellationRequested();
        await OfficeFileCommit.WriteAsync(path, buffer.WriteTo, policy, cancellationToken).ConfigureAwait(false);
    }

    internal static async Task ToStreamAsync(Stream destination, Action<Stream> save, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        using OfficeBoundedMemoryStream buffer = Serialize(save, options);
        cancellationToken.ThrowIfCancellationRequested();
        await OfficeStreamWriter.WriteAsync(destination, (output, cancellation) => {
            buffer.Position = 0;
            return buffer.CopyToAsync(output, 81920, cancellation);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Path save for documents whose saver picks the file format from the extension (DOC, XLS, PPT, templates, macro-enabled
    /// files): the document is saved under the destination's file name in a private folder, checked against the limit and
    /// then committed with the conflict policy.
    /// </summary>
    internal static void ToStagedPath(string path, Action<string> saveToPath, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(saveToPath);
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        string directory = OfficeTemporaryDirectory.Create("officeimo-bounded-save-");
        try {
            string staged = Path.Combine(directory, Path.GetFileName(Path.GetFullPath(path)));
            saveToPath(staged);
            cancellationToken.ThrowIfCancellationRequested();
            EnsureWithinLimit(new FileInfo(staged).Length, options);
            OfficeFileCommit.Write(path, output => { using FileStream input = File.OpenRead(staged); input.CopyTo(output); }, cancellationToken, policy);
        } finally {
            try { Directory.Delete(directory, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    internal static async Task ToStagedPathAsync(string path, Func<string, Task> saveToPath, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(saveToPath);
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        string directory = OfficeTemporaryDirectory.Create("officeimo-bounded-save-");
        try {
            string staged = Path.Combine(directory, Path.GetFileName(Path.GetFullPath(path)));
            await saveToPath(staged).ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
            EnsureWithinLimit(new FileInfo(staged).Length, options);
            await OfficeFileCommit.WriteAsync(path, output => { using FileStream input = File.OpenRead(staged); input.CopyTo(output); }, policy, cancellationToken).ConfigureAwait(false);
        } finally {
            try { Directory.Delete(directory, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }

    internal static void EnsureWithinLimit(long length, OfficeOutputOptions options) {
        if (length > options.MaxOutputBytes) {
            throw new IOException("The output is " + length.ToString(System.Globalization.CultureInfo.InvariantCulture)
                + " bytes, more than MaxOutputBytes (" + options.MaxOutputBytes.ToString(System.Globalization.CultureInfo.InvariantCulture) + ") allows.");
        }
    }

    private static OfficeBoundedMemoryStream Serialize(Action<Stream> save, OfficeOutputOptions options) {
        ArgumentNullException.ThrowIfNull(save);
        var buffer = new OfficeBoundedMemoryStream(Math.Min(options.MaxOutputBytes, int.MaxValue));
        try {
            save(buffer);
            return buffer;
        } catch {
            buffer.Dispose();
            throw;
        }
    }
}
