namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    internal static void ApplyExternalSourceMetadata(
        OfficeDocumentReadResult result,
        string sourceId,
        DateTime? lastWriteUtc,
        long? lengthBytes,
        bool computeHashes,
        string? descendantContainerPath = null) {
        ArgumentNullException.ThrowIfNull(result);
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceId);

        result.Source ??= new OfficeDocumentSource();
        string? previousSourceId = result.Source.SourceId;
        result.Source.SourceId = sourceId;
        if (lastWriteUtc.HasValue) result.Source.LastWriteUtc = lastWriteUtc.Value.ToUniversalTime();
        if (lengthBytes.HasValue) result.Source.Length = lengthBytes;

        // Source identity participates in chunk hashes; update both together as one core operation.
        IReadOnlyList<ReaderChunk> chunks = result.Chunks ?? Array.Empty<ReaderChunk>();
        for (int index = 0; index < chunks.Count; index++) {
            ReaderChunk chunk = chunks[index];
            // A container can give its descendants locations while attributing their text to its own bytes.
            // Keep separately attributed source metadata only for recognized descendants with a distinct ID.
            if (ReaderNestedContent.IsDescendantPath(chunk.Location.Path, descendantContainerPath) &&
                !string.IsNullOrEmpty(chunk.SourceId) &&
                !string.Equals(chunk.SourceId, previousSourceId, StringComparison.Ordinal)) continue;
            chunk.SourceId = sourceId;
            if (lastWriteUtc.HasValue) chunk.SourceLastWriteUtc = lastWriteUtc.Value.ToUniversalTime();
            if (lengthBytes.HasValue) chunk.SourceLength = lengthBytes;
            chunk.ChunkHash = computeHashes ? ComputeChunkHash(chunk) : null;
        }
    }
    // Path handlers may reopen the source. Reject a changing source rather than combine content
    // from one revision with another revision's hash. Incremental callers validate between pulls.
    private static void ValidateUnchangedPathSource(ReaderSource source, CancellationToken token, bool verifyHash = true) =>
        ValidatePathSourceRevision(source, ReaderSource.FromPath(source.Path, verifyHash && source.SourceHash != null, token, reuseHash: false), verifyHash);

    private static async Task ValidateUnchangedPathSourceAsync(ReaderSource source, CancellationToken token) =>
        ValidatePathSourceRevision(source, await ReaderSource.FromPathAsync(source.Path, source.SourceHash != null, token).ConfigureAwait(false), verifyHash: true);

    private static void ValidateUnchangedOpenedSource(ReaderSource source, Stream stream, ReaderOptions options, CancellationToken token) =>
        ValidatePathSourceRevision(source, ReaderSource.FromStream(stream, source.Path, "memory", options, source.SourceHash != null, token,
            reuseHash: false), verifyHash: true);

    private static void ValidatePathSourceRevision(ReaderSource source, ReaderSource current, bool verifyHash) {
        if (source.Length != current.Length || source.LastWriteUtc != current.LastWriteUtc ||
            (verifyHash && source.SourceHash != null && source.SourceHash != current.SourceHash))
            throw new IOException("Source changed while Reader was extracting '" + source.Path + "'. Retry with a stable source.");
    }
}
