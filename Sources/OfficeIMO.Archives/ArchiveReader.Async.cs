namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Opens an archive read from a stream. A nonseekable source is read asynchronously into private staging
    /// (memory up to 8 MiB, then a temporary file) within <see cref="ArchiveReaderOptions.MaxInputBytes"/>; indexing then
    /// runs on the calling thread, as it does for a seekable source.</summary>
    /// <inheritdoc cref="Open(Stream, ArchiveReaderOptions?, CancellationToken)"/>
    public static async Task<ArchiveReader> OpenAsync(Stream source, ArchiveReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (source.CanSeek) return Open(source, options, cancellationToken);
        using ArchiveSpillStream staged = await StageAsync(source, options ?? new ArchiveReaderOptions(), cancellationToken).ConfigureAwait(false);
        return Open(staged, options, cancellationToken);
    }

    /// <summary>Extracts an archive read from a stream. A nonseekable source is read asynchronously into private staging
    /// within <see cref="ArchiveReaderOptions.MaxInputBytes"/>; verification and extraction then run on the calling thread.</summary>
    /// <inheritdoc cref="Extract(Stream, string, ArchiveExtractionOptions?, CancellationToken)"/>
    public static async Task<ArchiveExtractionResult> ExtractAsync(Stream source, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (source.CanSeek) return Extract(source, destinationDirectory, options, cancellationToken);
        using ArchiveSpillStream staged = await StageAsync(source, options ?? new ArchiveExtractionOptions(), cancellationToken).ConfigureAwait(false);
        return Extract(staged, destinationDirectory, options, cancellationToken);
    }

    private static async Task<ArchiveSpillStream> StageAsync(Stream source, ArchiveReaderOptions options, CancellationToken token) {
        if (!source.CanRead) throw new ArgumentException("A readable stream is required.", nameof(source));
        long limit = options.MaxInputBytes;
        var staged = new ArchiveSpillStream();
        try {
            var buffer = new byte[81920];
            int read;
            while ((read = await source.ReadAsync(buffer, 0, buffer.Length, token).ConfigureAwait(false)) > 0) {
                if (staged.Length + read > limit) throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxInputBytes), limit);
                staged.Write(buffer, 0, read);
            }
            staged.Position = 0;
            return staged;
        } catch {
            staged.Dispose();
            throw;
        }
    }
}
