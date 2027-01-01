namespace OfficeIMO.Reader;

/// <summary>
/// Lets a Reader handler delegate nested content to the same immutable handler set that selected it.
/// </summary>
/// <remarks>
/// Archive, mailbox, and attachment adapters use this context to preserve selective package composition.
/// The context is available while a handler is executing; callers outside a Reader operation have no
/// registered nested handlers.
/// </remarks>
public static class ReaderNestedContent {
    /// <summary>Returns true when the active Reader has a stream handler registered for the source name.</summary>
    public static bool CanRead(string sourceName) {
        if (string.IsNullOrWhiteSpace(sourceName)) return false;
        return DocumentReaderEngine.CanReadNestedSource(sourceName);
    }

    /// <summary>Finds a handler for nested content whose name does not identify its format. The stream position is restored.</summary>
    internal static bool CanReadContent(Stream stream, string sourceName, ReaderOptions options, CancellationToken cancellationToken,
        out ReaderInputKind kind) => DocumentReaderEngine.CanReadNestedContent(stream, sourceName, options, cancellationToken, out kind);

    /// <summary>Whether nested content is text rather than a binary format. The stream position is restored.</summary>
    internal static bool IsText(Stream stream) => DocumentReaderEngine.IsNestedText(stream);

    /// <summary>Copies a forward-only stream so its content can be recognized. The limits of the nested read apply; nothing is reserved.</summary>
    internal static Stream Buffer(Stream stream, string sourceName, ReaderOptions? options, CancellationToken cancellationToken) =>
        Buffer(stream, sourceName, options, ReaderReadScope.Current?.Budget, cancellationToken, out _);

    private static Stream Buffer(Stream stream, string sourceName, ReaderOptions? options, ReaderOperationBudget? budget,
        CancellationToken cancellationToken, out bool ownsInput) {
        using var bounded = new ReaderIncrementalInputStream(stream, budget?.RemainingNestedBytes, cancellationToken,
            nameof(ReaderResourceLimits.MaxNestedInputBytes), budget?.NestedInputMaximum);
        ReaderOptions effective = DocumentReaderEngine.NormalizeOptions(options);
        return ReaderInputLimits.EnsureSeekableReadStream(bounded,
            DocumentReaderEngine.ResolveStreamMaxInputBytes(sourceName, effective, streamCanSeek: false),
            DocumentReaderEngine.ResolveStreamInputLimitProbe(sourceName, effective), cancellationToken, out ownsInput);
    }

    /// <summary>Reads nested content through the active Reader handler set.</summary>
    public static IReadOnlyList<ReaderChunk> Read(
        Stream stream,
        string sourceName,
        ReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
        return ReadDocument(stream, sourceName, options, cancellationToken).Chunks;
    }

    /// <summary>Reads a nested source without discarding its rich links, forms, assets or metadata.</summary>
    /// <remarks>The containing rich read captures the result in NestedDocuments. SourceName also identifies
    /// its container-relative or virtual path. The caller retains ownership of the stream.</remarks>
    public static OfficeDocumentReadResult ReadDocument(Stream stream, string sourceName,
        ReaderOptions? options = null, CancellationToken cancellationToken = default) {
        return ReadDocumentInContainer(stream, sourceName, sourceName, options, cancellationToken);
    }

    // With record the containing read lists the result in NestedDocuments. Content the caller puts into its own text is not
    // listed, and is read in full, because some handlers make no smaller result.
    internal static OfficeDocumentReadResult ReadDocumentInContainer(Stream stream, string sourceName, string containerPath,
        ReaderOptions? options, CancellationToken cancellationToken, bool record = true) {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
        OfficeDocumentReadResult result;
        using (ReaderReadScope.Enter(options, nested: true, full: !record)) {
            var budget = ReaderReadScope.Current?.Budget;
            Stream input = stream;
            bool ownsInput = false;
            try {
                if (budget != null && !budget.IsReserved(stream)) {
                    if (!stream.CanSeek) {
                        budget.ReserveNestedInput(0);
                        input = Buffer(stream, sourceName, options, budget, cancellationToken, out ownsInput);
                        budget.ReserveNestedBytes(input.Length);
                    } else {
                        budget.ReserveNestedInput(input.Length);
                    }
                }
                result = DocumentReaderEngine.ReadDocument(input, sourceName, options, cancellationToken);
            } catch (OfficeLimitExceededException exception) when (ReaderLimit.ForNestedDocument(exception) is var nested && nested != exception) {
                throw nested;
            } finally { if (ownsInput) input.Dispose(); }
        }
        if (record) ReaderReadScope.RecordNested(containerPath, result);
        return result;
    }

    /// <summary>Reserves decoded input bytes before an archive adapter allocates an entry payload.</summary>
    internal static void ReserveDecodedInput(long bytes) => ReaderReadScope.Current?.Budget?.ReserveNestedInput(bytes);
    internal static void MarkReservedPayload(byte[] bytes) => ReaderReadScope.Current?.Budget?.MarkReservedPayload(bytes);

    internal static bool IsDescendantPath(string? path, string? containerPath) {
        if (string.IsNullOrEmpty(containerPath) || path is null || !StartsWithPath(path, containerPath!))
            return false;
        int suffix = containerPath!.Length;
        return path.Length - suffix >= 2 &&
            ((path[suffix] == '!' && path[suffix + 1] == '/') ||
             (path[suffix] == ':' && path[suffix + 1] == ':'));
    }

    // Containers report their entries with forward slashes, also when Windows gave the container's path with backslashes.
    private static bool StartsWithPath(string path, string prefix) =>
        path.StartsWith(prefix, StringComparison.Ordinal) ||
        Path.DirectorySeparatorChar == '\\' && path.Length >= prefix.Length &&
        string.Equals(path.Substring(0, prefix.Length).Replace('\\', '/'), prefix.Replace('\\', '/'), StringComparison.Ordinal);
}
