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
        options ??= new ArchiveReaderOptions();
        using ArchiveSpillStream staged = await StageAsync(source, options, cancellationToken).ConfigureAwait(false);
        try {
            return Open(staged, options, cancellationToken, options.SourceName == null ? null : Path.GetFileName(options.SourceName),
                formatHint: null, inputAdmitted: options.OperationBudget != null);
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Extracts an archive read from a stream. A nonseekable source is read asynchronously into private staging
    /// within <see cref="ArchiveReaderOptions.MaxInputBytes"/>; verification and extraction then run on the calling thread.</summary>
    /// <inheritdoc cref="Extract(Stream, string, ArchiveExtractionOptions?, CancellationToken)"/>
    public static async Task<ArchiveExtractionResult> ExtractAsync(Stream source, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (source.CanSeek) return Extract(source, destinationDirectory, options, cancellationToken);
        options ??= new ArchiveExtractionOptions();
        using ArchiveSpillStream staged = await StageAsync(source, options, cancellationToken).ConfigureAwait(false);
        return ArchiveExtractor.ExtractStaged(staged, destinationDirectory, options, options.OperationBudget != null, cancellationToken);
    }

    private static async Task<ArchiveSpillStream> StageAsync(Stream source, ArchiveReaderOptions options, CancellationToken token) {
        if (!source.CanRead) throw new ArgumentException("A readable stream is required.", nameof(source));
        long limit = options.MaxInputBytes;
        // A shared budget is charged as each chunk arrives, so an exhausted allowance stops staging early and keeps its charges.
        ArchiveOperationBudget? shared = options.OperationBudget;
        shared?.AdmitInput(0);
        var staged = new ArchiveSpillStream();
        try {
            var buffer = new byte[81920];
            while (true) {
                long remaining = limit - staged.Length;
                long budget = shared == null ? remaining : Math.Min(remaining, shared.RemainingInputBytes);
                // Read one byte past the allowance so that exceeding it is detected rather than truncated.
                int count = budget >= buffer.Length ? buffer.Length : (int)budget + 1;
                int read = await source.ReadAsync(buffer, 0, count, token).ConfigureAwait(false);
                if (read == 0) break;
                if (read > remaining) throw ArchiveLimits.Exceeded(nameof(ArchiveReaderOptions.MaxInputBytes), limit);
                shared?.AdmitInput(read);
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
