namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    public static IEnumerable<ReaderChunk> Read(
        Stream stream,
        string? sourceName = null,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ValidateReadableStream(stream);
        ReaderOptions effective = NormalizeOptions(options);
        using var readScope = ReaderReadScope.Enter(effective);
        string logicalName = NormalizeLogicalSourceName(sourceName, "memory");
        Stream readStream = ReaderInputLimits.EnsureSeekableReadStream(
            stream,
            ResolveStreamMaxInputBytes(logicalName, effective, stream.CanSeek),
            ResolveStreamInputLimitProbe(logicalName, effective),
            cancellationToken,
            out bool ownsReadStream);
        try {
            if (!TryResolveStreamHandler(
                    readStream,
                    logicalName,
                    effective,
                    cancellationToken,
                    out ReaderHandlerDescriptor handler,
                    out ReaderDetectionResult detection)) {
                throw CreateUnsupportedInputException(logicalName, detection);
            }

            return ReadResolvedStream(
                readStream,
                logicalName,
                effective,
                handler,
                cancellationToken);
        } finally {
            if (ownsReadStream) readStream.Dispose();
        }
    }

    private static ReaderChunk[] ReadResolvedStream(
        Stream readStream,
        string logicalName,
        ReaderOptions effective,
        ReaderHandlerDescriptor handler,
        CancellationToken cancellationToken) =>
        ReadResolvedStream(readStream, logicalName, effective, handler, cancellationToken, out _);

    private static ReaderChunk[] ReadResolvedStream(
        Stream readStream,
        string logicalName,
        ReaderOptions effective,
        ReaderHandlerDescriptor handler,
        CancellationToken cancellationToken,
        out ReaderSource source,
        ReaderSource? sourceOverride = null) {
        long position = readStream.Position;
        source = sourceOverride ?? ReaderSource.FromStream(readStream, logicalName, "memory", effective,
            ShouldComputeSourceHash(handler, effective), cancellationToken, reuseHash: false);
        readStream.Position = position;
        IEnumerable<ReaderChunk> chunks;
        if (handler.ReadStream != null) {
            chunks = handler.ReadStream(readStream, logicalName, effective, cancellationToken)
                ?? throw new InvalidOperationException($"Reader handler '{handler.Id}' returned null chunks.");
        } else if (handler.ReadDocumentStream != null) {
            OfficeDocumentReadResult result = ValidateDocumentResult(
                handler.ReadDocumentStream(readStream, logicalName, effective, cancellationToken),
                handler.Id);
            chunks = ReaderReadScope.Complete(result).Chunks ?? Array.Empty<ReaderChunk>();
        } else if (handler.ReadDocumentStreamAsync != null) {
            throw CreateAsyncOnlyHandlerException(handler.Id, "stream");
        } else {
            throw new NotSupportedException($"Reader handler '{handler.Id}' does not support stream input.");
        }

        ReaderSource chunkSource = source;
        return chunks
            .Select(chunk => chunkSource.Enrich(chunk, effective.ComputeHashes))
            .ToArray();
    }

    public static IEnumerable<ReaderChunk> Read(
        byte[] bytes,
        string? sourceName = null,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        using var stream = new MemoryStream(bytes, writable: false);
        return Read(stream, sourceName, options, cancellationToken).ToArray();
    }

    private static NotSupportedException CreateUnsupportedInputException(string sourceName, ReaderDetectionResult detection) {
        string kind = detection.ContentExtension != null && detection.Kind == detection.ContentKind
            ? detection.MediaType + ", " + detection.ContentExtension
            : detection.Kind == ReaderInputKind.Unknown ? "unknown" : detection.Kind.ToString();
        return new NotSupportedException(
            $"No registered Reader handler accepts '{sourceName}' (detected kind: {kind}). " +
            "Install the matching OfficeIMO.Reader.<Format> package and add its handler to OfficeDocumentReaderBuilder.");
    }
}
