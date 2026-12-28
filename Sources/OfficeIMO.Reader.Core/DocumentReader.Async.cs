namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    internal const int DefaultMaxConcurrentReads = 4;
    internal const int MaxConcurrentReads = 64;

    /// <summary>
    /// Asynchronously reads a file into normalized chunks. Native async handlers are awaited directly;
    /// synchronous path handlers run on a worker while preserving their file-specific behavior.
    /// </summary>
    public static async Task<IReadOnlyList<ReaderChunk>> ReadAsync(
        string path,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) {
            return await Task.Run(() => ReadDirectoryBundle(path, options, cancellationToken).Chunks,
                cancellationToken).ConfigureAwait(false);
        }
        ValidateFilePath(path);
        ReaderOptions opt = NormalizeOptions(options);
        using var readScope = ReaderReadScope.Enter(opt);
        EnforceFileSize(path, ResolveInitialMaxInputBytes(path, opt));

        HandlerDetectionResolution resolution = await ResolvePathHandlerAsync(path, opt, cancellationToken).ConfigureAwait(false);
        if (resolution.Handler?.ReadDocumentPathAsync != null) {
            ReaderHandlerDescriptor handler = resolution.Handler;
            cancellationToken.ThrowIfCancellationRequested();
            SourceInfo source = await BuildSourceInfoFromPathAsync(path,
                ShouldComputeSourceHash(handler, opt), cancellationToken).ConfigureAwait(false);
            OfficeDocumentReadResult result = await ValidateDocumentTaskAsync(
                handler.ReadDocumentPathAsync(path, opt, cancellationToken),
                handler.Id).ConfigureAwait(false);
            await ValidateUnchangedPathSourceAsync(source, cancellationToken).ConfigureAwait(false);
            return EnrichChunks(ReaderReadScope.Complete(result).Chunks, source, opt.ComputeHashes, cancellationToken);
        }

        if (resolution.Handler == null) throw CreateUnsupportedInputException(path, resolution.Detection);
        // File handlers may use physical paths, timestamps and container-relative identities.
        // A stream delegate is not necessarily equivalent to the file delegate.
        return await Task.Run<IReadOnlyList<ReaderChunk>>(
            () => Read(path, opt, cancellationToken).ToArray(), cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously reads a stream into normalized chunks. The caller retains ownership of the stream.
    /// </summary>
    public static async Task<IReadOnlyList<ReaderChunk>> ReadAsync(
        Stream stream,
        string? sourceName = null,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ValidateReadableStream(stream);
        ReaderOptions opt = NormalizeOptions(options);
        using var readScope = ReaderReadScope.Enter(opt);
        string logicalSourceName = NormalizeLogicalSourceName(sourceName, "memory");

        cancellationToken.ThrowIfCancellationRequested();
        Stream readStream = await ReaderInputLimits.EnsureSeekableReadStreamAsync(
            stream,
            ResolveStreamMaxInputBytes(logicalSourceName, opt,
                stream.CanSeek),
            ResolveStreamInputLimitProbe(logicalSourceName, opt),
            cancellationToken).ConfigureAwait(false);
        bool ownsReadStream = !ReferenceEquals(readStream, stream);
        try {
            HandlerDetectionResolution resolution = await ResolveStreamHandlerAsync(
                readStream,
                logicalSourceName,
                opt,
                cancellationToken).ConfigureAwait(false);
            if (resolution.Handler?.ReadDocumentStreamAsync != null) {
                ReaderHandlerDescriptor handler = resolution.Handler;
                SourceInfo source = await BuildSourceInfoFromStreamAsync(readStream,
                    logicalSourceName, ShouldComputeSourceHash(handler, opt), cancellationToken).ConfigureAwait(false);
                OfficeDocumentReadResult result = await ValidateDocumentTaskAsync(
                    handler.ReadDocumentStreamAsync(readStream, logicalSourceName, opt, cancellationToken),
                    handler.Id).ConfigureAwait(false);
                return EnrichChunks(ReaderReadScope.Complete(result).Chunks, source, opt.ComputeHashes, cancellationToken);
            }

            return Read(readStream, logicalSourceName, opt, cancellationToken).ToArray();
        } finally {
            if (ownsReadStream) {
                readStream.Dispose();
            }
        }
    }

    /// <summary>
    /// Asynchronously reads bytes into normalized chunks.
    /// </summary>
    public static async Task<IReadOnlyList<ReaderChunk>> ReadAsync(
        byte[] bytes,
        string? sourceName = null,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        using var stream = new MemoryStream(bytes, writable: false);
        return await ReadAsync(stream, sourceName, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously reads a file into the shared rich document envelope.
    /// </summary>
    public static async Task<OfficeDocumentReadResult> ReadDocumentAsync(
        string path,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) {
            return await Task.Run(() => ReadDirectoryBundle(path, options, cancellationToken),
                cancellationToken).ConfigureAwait(false);
        }
        ValidateFilePath(path);
        ReaderOptions opt = NormalizeOptions(options);
        if (opt.OpenFile != null) return await ReadOpenedDocumentAsync(path, opt, cancellationToken).ConfigureAwait(false);
        using var readScope = ReaderReadScope.Enter(opt);
        EnforceFileSize(path, ResolveInitialMaxInputBytes(path, opt));

        HandlerDetectionResolution resolution = await ResolvePathHandlerAsync(path, opt, cancellationToken).ConfigureAwait(false);
        if (resolution.Handler?.ReadDocumentPathAsync != null) {
            ReaderHandlerDescriptor handler = resolution.Handler;
            cancellationToken.ThrowIfCancellationRequested();
            SourceInfo source = await BuildSourceInfoFromPathAsync(path,
                ShouldComputeSourceHash(handler, opt), cancellationToken).ConfigureAwait(false);
            OfficeDocumentReadResult result = await ValidateDocumentTaskAsync(
                handler.ReadDocumentPathAsync(path, opt, cancellationToken),
                handler.Id).ConfigureAwait(false);
            await ValidateUnchangedPathSourceAsync(source, cancellationToken).ConfigureAwait(false);
            return ReaderReadScope.Complete(ApplyDetectionDiagnostics(FinalizeHandlerDocumentResult(result, source, opt.ComputeHashes), resolution.Detection));
        }

        if (resolution.Handler == null) throw CreateUnsupportedInputException(path, resolution.Detection);
        return await Task.Run(
            () => ReadDocument(path, opt, cancellationToken), cancellationToken).ConfigureAwait(false);
    }

    // Reads the one file the host opened, and reports it as the file at the path.
    private static async Task<OfficeDocumentReadResult> ReadOpenedDocumentAsync(string path, ReaderOptions options, CancellationToken cancellationToken) {
        options.LocalPath = path;
        SourceInfo source = BuildSourceInfoFromPath(path, computeHash: false, cancellationToken);
        using FileStream stream = options.OpenFile!(path);
        OfficeDocumentReadResult result = await ReadDocumentAsync(stream, path, options, cancellationToken).ConfigureAwait(false);
        ValidateUnchangedPathSource(source, cancellationToken);
        ApplyExternalSourceMetadata(result, source.SourceId, source.LastWriteUtc, source.Length, options.ComputeHashes, path);
        return result;
    }

    /// <summary>
    /// Asynchronously reads a stream into the shared rich document envelope. The caller retains ownership of the stream.
    /// </summary>
    public static async Task<OfficeDocumentReadResult> ReadDocumentAsync(
        Stream stream,
        string? sourceName = null,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ValidateReadableStream(stream);
        ReaderOptions opt = NormalizeOptions(options);
        using var readScope = ReaderReadScope.Enter(opt);
        string logicalSourceName = NormalizeLogicalSourceName(sourceName, "memory", opt.LocalPath);
        bool readInPlace = opt.LocalPath != null && opt.LocalPath == sourceName;

        cancellationToken.ThrowIfCancellationRequested();
        Stream readStream = await ReaderInputLimits.EnsureSeekableReadStreamAsync(
            stream,
            ResolveStreamMaxInputBytes(logicalSourceName, opt,
                stream.CanSeek),
            ResolveStreamInputLimitProbe(logicalSourceName, opt),
            cancellationToken, readInPlace).ConfigureAwait(false);
        bool ownsReadStream = !ReferenceEquals(readStream, stream);
        try {
            HandlerDetectionResolution resolution = await ResolveStreamHandlerAsync(
                readStream,
                logicalSourceName,
                opt,
                cancellationToken).ConfigureAwait(false);
            if (resolution.Handler?.ReadDocumentStreamAsync != null) {
                ReaderHandlerDescriptor handler = resolution.Handler;
                SourceInfo source = await BuildSourceInfoFromStreamAsync(readStream,
                    logicalSourceName, ShouldComputeSourceHash(handler, opt), cancellationToken).ConfigureAwait(false);
                OfficeDocumentReadResult result = await ValidateDocumentTaskAsync(
                    handler.ReadDocumentStreamAsync(readStream, logicalSourceName, opt, cancellationToken),
                    handler.Id).ConfigureAwait(false);
                if (readInPlace) ValidateUnchangedOpenedSource(source, readStream, cancellationToken);
                return ReaderReadScope.Complete(ApplyDetectionDiagnostics(FinalizeHandlerDocumentResult(result, source, opt.ComputeHashes), resolution.Detection));
            }

            return ReadDocument(readStream, logicalSourceName, opt, cancellationToken);
        } finally {
            if (ownsReadStream) {
                readStream.Dispose();
            }
        }
    }

    /// <summary>
    /// Asynchronously reads bytes into the shared rich document envelope.
    /// </summary>
    public static async Task<OfficeDocumentReadResult> ReadDocumentAsync(
        byte[] bytes,
        string? sourceName = null,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        using var stream = new MemoryStream(bytes, writable: false);
        return await ReadDocumentAsync(stream, sourceName, options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously reads a bounded set of files with deterministic result ordering.
    /// </summary>
    public static Task<IReadOnlyList<OfficeDocumentReadResult>> ReadDocumentsAsync(
        IEnumerable<string> paths,
        ReaderOptions? options = null,
        ReaderBatchOptions? batchOptions = null,
        CancellationToken cancellationToken = default) {
        var policy = new ReaderBatchReadPolicy(options, batchOptions);
        return ReaderBatchExecutor.ExecuteAsync(
            paths,
            policy.BatchOptions,
            DefaultMaxConcurrentReads,
            MaxConcurrentReads,
            (index, path, token) => policy.ReadAsync(path, ReadDocumentAsync, token),
            onCompleted: null,
            cancellationToken);
    }

    private static IReadOnlyList<ReaderChunk> EnrichChunks(
        IReadOnlyList<ReaderChunk>? chunks,
        SourceInfo source,
        bool computeHashes,
        CancellationToken cancellationToken) {
        if (chunks == null || chunks.Count == 0) {
            return Array.Empty<ReaderChunk>();
        }

        var enriched = new ReaderChunk[chunks.Count];
        for (int index = 0; index < chunks.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            enriched[index] = EnrichChunk(chunks[index], source, computeHashes);
        }
        return enriched;
    }

    private static void ValidateFilePath(string path) {
        ArgumentNullException.ThrowIfNull(path);
        if (Directory.Exists(path)) {
            throw new IOException($"'{path}' is a directory. Use {nameof(ReadFolder)}(...) to ingest directories.");
        }
        if (!File.Exists(path)) throw new FileNotFoundException($"File '{path}' doesn't exist.", path);
    }

    private static void ValidateReadableStream(Stream stream) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
    }

    private static InvalidOperationException CreateAsyncOnlyHandlerException(string handlerId, string inputKind) {
        return new InvalidOperationException(
            $"Reader handler '{handlerId}' only provides asynchronous {inputKind} reading. Use ReadAsync(...) or ReadDocumentAsync(...).");
    }

    private static FileStream OpenAsyncReadStream(string path) => new FileStream(
        path,
        FileMode.Open,
        FileAccess.Read,
        FileShare.ReadWrite | FileShare.Delete,
        bufferSize: 64 * 1024,
        useAsync: true);

    private static async Task<OfficeDocumentReadResult> ValidateDocumentTaskAsync(
        Task<OfficeDocumentReadResult>? task,
        string handlerId) {
        if (task == null) {
            throw new InvalidOperationException($"Reader handler '{handlerId}' returned a null asynchronous operation.");
        }

        return ValidateDocumentResult(await task.ConfigureAwait(false), handlerId);
    }
}
