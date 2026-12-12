using OfficeIMO.Core.Internal;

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

    internal static void Write(string filePath, Func<ContentLineWriterOptions, byte[]> serialize, ContentLineWriterOptions options) {
        ArgumentNullException.ThrowIfNull(filePath);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(options.FileConflict, nameof(options.FileConflict), filePath);
        byte[] bytes = serialize(options);
        OfficeFileCommit.WriteAllBytes(filePath, bytes, conflict);
        ReportCompleted(options, bytes, Path.GetFullPath(filePath));
    }

    internal static void Write(Stream stream, Func<ContentLineWriterOptions, byte[]> serialize, ContentLineWriterOptions options) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        byte[] bytes = serialize(options);
        OfficeStreamWriter.WriteAllBytes(stream, bytes);
        ReportCompleted(options, bytes, null);
    }

    internal static async Task WriteAsync(string filePath, Func<ContentLineWriterOptions, byte[]> serialize,
        ContentLineWriterOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(filePath);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(options.FileConflict, nameof(options.FileConflict), filePath);
        byte[] bytes = serialize(options);
        await OfficeFileCommit.WriteAllBytesAsync(filePath, bytes, conflict, cancellationToken).ConfigureAwait(false);
        ReportCompleted(options, bytes, Path.GetFullPath(filePath));
    }

    internal static async Task WriteAsync(Stream stream, Func<ContentLineWriterOptions, byte[]> serialize,
        ContentLineWriterOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        byte[] bytes = serialize(options);
        await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
        ReportCompleted(options, bytes, null);
    }

    private static void ReportCompleted(ContentLineWriterOptions options, byte[] bytes, string? path) =>
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: path, completedBytes: bytes.LongLength));
}
