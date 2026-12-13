namespace OfficeIMO.Email;

internal static class ContentLineDocumentIO {
    internal static byte[] Read(string filePath, ContentLineReaderOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(filePath);
        using (FileStream stream = File.OpenRead(filePath)) return Read(stream, options, cancellationToken);
    }

    internal static byte[] Read(Stream stream, ContentLineReaderOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        return EmailByteReader.ReadAll(stream, options.MaxInputBytes,
            nameof(ContentLineReaderOptions.MaxInputBytes), cancellationToken);
    }

    internal static async Task<byte[]> ReadAsync(string filePath, ContentLineReaderOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(filePath);
        using (FileStream stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read,
            81920, FileOptions.Asynchronous | FileOptions.SequentialScan)) {
            return await ReadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        }
    }

    internal static Task<byte[]> ReadAsync(Stream stream, ContentLineReaderOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        return EmailByteReader.ReadAllAsync(stream, options.MaxInputBytes,
            nameof(ContentLineReaderOptions.MaxInputBytes), cancellationToken);
    }
}
