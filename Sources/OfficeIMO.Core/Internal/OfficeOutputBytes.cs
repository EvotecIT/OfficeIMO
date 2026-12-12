namespace OfficeIMO.Core.Internal;

/// <summary>
/// Writes a completed in-memory output within the call's <see cref="OfficeOutputOptions.MaxOutputBytes"/> and, for path saves,
/// its <see cref="OfficeOutputOptions.FileConflict"/>. Stream saves replace the contents of a seekable stream and rewind it.
/// </summary>
internal static class OfficeOutputBytes {
    /// <summary>Throws when <paramref name="bytes"/> is larger than the output limit; otherwise returns it.</summary>
    internal static byte[] Check(byte[] bytes, OfficeOutputOptions options) {
        ArgumentNullException.ThrowIfNull(bytes);
        ArgumentNullException.ThrowIfNull(options);
        OfficeBoundedDocumentSave.EnsureWithinLimit(bytes.Length, options);
        return bytes;
    }

    internal static void ToPath(string path, byte[] bytes, OfficeOutputOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        Check(bytes, options);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeFileCommit.Write(path, stream => stream.Write(bytes, 0, bytes.Length), cancellationToken, policy);
    }

    internal static Task ToPathAsync(string path, byte[] bytes, OfficeOutputOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        Check(bytes, options);
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeFileCommit.WriteAllBytesAsync(path, bytes, policy, cancellationToken);
    }

    internal static void ToStream(Stream destination, byte[] bytes, OfficeOutputOptions options) {
        ArgumentNullException.ThrowIfNull(destination);
        OfficeStreamWriter.WriteAllBytes(destination, Check(bytes, options));
    }

    internal static Task ToStreamAsync(Stream destination, byte[] bytes, OfficeOutputOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        return OfficeStreamWriter.WriteAllBytesAsync(destination, Check(bytes, options), cancellationToken);
    }
}
