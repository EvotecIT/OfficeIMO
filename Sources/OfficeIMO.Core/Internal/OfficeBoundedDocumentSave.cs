namespace OfficeIMO.Core.Internal;

/// <summary>
/// Writes a converted document within the call's output byte limit and file-conflict policy. The document is serialized
/// into a bounded buffer first, so an output over the limit never reaches the destination.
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
        buffer.WriteTo(destination);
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
        buffer.Position = 0;
        await buffer.CopyToAsync(destination, 81920, cancellationToken).ConfigureAwait(false);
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
