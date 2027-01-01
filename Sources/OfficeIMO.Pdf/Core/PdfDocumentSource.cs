using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;

namespace OfficeIMO.Pdf;

/// <summary>
/// Holds the immutable bytes and read contract for an opened PDF. Path and stream inputs are read into a buffer
/// the source owns, buffers produced inside OfficeIMO.Pdf are adopted, and borrowed memory is read in place while
/// the caller keeps it available and unchanged.
/// </summary>
internal sealed class PdfDocumentSource : IDisposable {
    private readonly ReadOnlyMemory<byte> _bytes;
    private readonly PdfSeekableInput? _seekable;
    private readonly PdfReadDocument? _seekableReader;
    private byte[]? _seekableSnapshot;
    private readonly bool _borrowed;
    private readonly PdfReadCache<PdfReadDocument> _readCache = new();
    // Reads that ask for artifact text parse the source once more with it included. That one parse is kept
    // beside the canonical one, so repeated reads reuse it; it is never cached on failure or cancellation.
    private readonly PdfReadCache<PdfReadDocument> _artifactTextReadCache = new();
    private PdfLoadOptions? _artifactTextOptions;
    private readonly Func<PdfLoadOptions>? _createOptions;
    private PdfLoadOptions? _options;
    private readonly bool _canonicalRewrittenOutput;
    private ExceptionDispatchInfo? _readFailure;
    private StructuralMarkerSnapshot? _structuralMarkers;
    /// <summary>What redactions have read of these bytes.</summary>
    internal PdfRedactionReadPages RedactionReadPages { get; set; } = new();

    private PdfDocumentSource(ReadOnlyMemory<byte> bytes, PdfLoadOptions options, bool canonicalRewrittenOutput = false,
        bool borrowed = false) {
        _bytes = bytes;
        _borrowed = borrowed;
        _options = options.Snapshot(null, null, includeInput: true);
        _canonicalRewrittenOutput = canonicalRewrittenOutput;
    }

    private PdfDocumentSource(byte[] rewrittenBytes, Func<PdfLoadOptions> createOptions) {
        _bytes = rewrittenBytes;
        _createOptions = createOptions;
        _canonicalRewrittenOutput = true;
    }

    private PdfDocumentSource(byte[] bytes, Func<PdfLoadOptions> createOptions, PdfReadDocument readDocument) {
        _bytes = bytes;
        _createOptions = createOptions;
        _readCache = new PdfReadCache<PdfReadDocument>(readDocument);
    }

    private PdfDocumentSource(byte[] bytes, PdfLoadOptions options, PdfReadDocument readDocument) {
        _bytes = bytes;
        _options = options.Snapshot(null, null, includeInput: true);
        _readCache = new PdfReadCache<PdfReadDocument>(readDocument);
    }

    private PdfDocumentSource(PdfSeekableInput seekable, PdfLoadOptions options, PdfReadDocument readDocument) {
        _seekable = seekable;
        _seekableReader = readDocument;
        _options = options;
        _readCache = new PdfReadCache<PdfReadDocument>(readDocument);
    }

    internal bool IsSeekable => _seekable is not null;
    internal int Length => _seekable?.Length ?? _bytes.Length;
    /// <summary>
    /// Borrowed and seekable input is hashed for the pipeline report when something first asks for that report,
    /// while the caller still keeps the input unchanged.
    /// </summary>
    internal bool DefersArtifact => _borrowed || IsSeekable;
    /// <summary>The page count of the canonical parse, or null while the source has no successful parse.</summary>
    internal int? ParsedPageCount => _readCache.TryGet(out PdfReadDocument document) ? document.Pages.Count : null;

    /// <summary>Immutable read settings captured when the source is opened.</summary>
    internal PdfLoadOptions Options {
        get {
            PdfLoadOptions? options = Volatile.Read(ref _options);
            if (options is not null) return options;
            options = _createOptions!();
            return Interlocked.CompareExchange(ref _options, options, null) ?? options;
        }
    }

    /// <summary>
    /// The source settings with artifact text included. The same instance is returned every time, so
    /// <see cref="Read"/> recognizes it and reuses its parse; it is <see cref="Options"/> itself when those already
    /// include artifact text.
    /// </summary>
    internal PdfLoadOptions ArtifactTextOptions {
        get {
            PdfLoadOptions? options = Volatile.Read(ref _artifactTextOptions);
            if (options is not null) return options;
            options = PdfLoadOptions.WithArtifactText(Options);
            return Interlocked.CompareExchange(ref _artifactTextOptions, options, null) ?? options;
        }
    }

    /// <summary>The exact encoded input window, which remains stable during document reads.</summary>
    internal ReadOnlyMemory<byte> Memory => GetMemory(CancellationToken.None);

    internal ReadOnlyMemory<byte> GetMemory(CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_seekable is null) return _bytes;
        byte[]? bytes = Volatile.Read(ref _seekableSnapshot);
        if (bytes is not null) return bytes;
        bytes = _seekable.ReadAt(0, _seekable.Length, cancellationToken);
        return Interlocked.CompareExchange(ref _seekableSnapshot, bytes, null) ?? bytes;
    }

    internal ReadOnlyMemory<byte> GetInspectionBytes(PdfReadDocument document, CancellationToken cancellationToken) {
        if (_seekable is not null && !document.RepairReport.HasIncompleteObjectCoverage)
            return _seekable.ReadAt(0, Math.Min(PdfSyntax.HeaderProbeLength, _seekable.Length), cancellationToken);
        return GetMemory(cancellationToken);
    }

    /// <summary>Provides an exact array for operations that require one.</summary>
    internal byte[] Bytes => GetWholeArrayOrCopy(Memory);

    internal static byte[] GetWholeArrayOrCopy(ReadOnlyMemory<byte> source) =>
        MemoryMarshal.TryGetArray(source, out ArraySegment<byte> segment) &&
        segment.Array is { } array && segment.Offset == 0 && segment.Count == array.Length
            ? array
            : source.ToArray();

    internal void ValidateDestination(Stream stream) {
        if (_seekable?.IsSource(stream) == true)
            throw new ArgumentException("The destination must differ from the PDF input stream.", nameof(stream));
    }

    internal void CopyTo(Stream destination, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_seekable is not null) {
            _seekable.CopyTo(destination, cancellationToken);
            return;
        }
        if (MemoryMarshal.TryGetArray(_bytes, out ArraySegment<byte> segment) &&
            segment.Array is { } array && segment.Offset == 0 && segment.Count == array.Length) {
            OfficeStreamWriter.CopyBytes(destination, array, cancellationToken);
            return;
        }

        const int chunkSize = 65536;
        ReadOnlySpan<byte> bytes = _bytes.Span;
#if !NET8_0_OR_GREATER
        byte[] buffer = segment.Array ?? new byte[Math.Min(chunkSize, bytes.Length)];
#endif
        for (int offset = 0; offset < bytes.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(chunkSize, bytes.Length - offset);
#if NET8_0_OR_GREATER
            destination.Write(bytes.Slice(offset, count));
#else
            if (segment.Array is null) {
                bytes.Slice(offset, count).CopyTo(buffer);
                destination.Write(buffer, 0, count);
            } else {
                destination.Write(buffer, segment.Offset + offset, count);
            }
#endif
            offset += count;
        }
        cancellationToken.ThrowIfCancellationRequested();
    }

    /// <summary>
    /// Returns the header and startxref counts of the immutable source bytes, reusing the last scan made under the same
    /// limits. Every output derived from this source sizes its read limits from these counts.
    /// </summary>
    internal PdfStructuralMarkerCounts GetStructuralMarkers(PdfReadLimits limits) {
        Guard.NotNull(limits, nameof(limits));
        StructuralMarkerSnapshot? snapshot = Volatile.Read(ref _structuralMarkers);
        if (snapshot is not null && ReferenceEquals(snapshot.Limits, limits)) {
            return snapshot.Counts;
        }

        // Loading counted both already. A rewritten output was loaded without looking for startxref in all its bytes.
        PdfStructuralMarkerCounts counts = !_canonicalRewrittenOutput && _readCache.TryGet(out PdfReadDocument document)
            ? new PdfStructuralMarkerCounts(document.SourceObjectHeaders, document.Security.StartXrefCount, 0, 0, 0, 0, 0)
            : PdfSyntax.CountSourceStructuralMarkers(Memory, limits);
        Volatile.Write(ref _structuralMarkers, new StructuralMarkerSnapshot(limits, counts));
        return counts;
    }

    /// <summary>Copies the source bytes for a caller-owned result.</summary>
    internal byte[] CopyBytes(CancellationToken cancellationToken = default) => _seekable is null
        ? _bytes.ToArray()
        : _seekable.ReadAt(0, _seekable.Length, cancellationToken);

    public void Dispose() => _seekable?.Dispose();

    /// <summary>Gives delayed report proofs a stable source and its own canonical parse.</summary>
    internal PdfDocumentSource DetachBorrowed(CancellationToken cancellationToken) =>
        _seekable is not null
            ? FromOwnedBytes(CopyBytes(cancellationToken), Options)
            : _borrowed ? FromOwnedBytes(PdfSyntax.CopyBytes(_bytes, 0, _bytes.Length, cancellationToken), Options) : this;

    /// <summary>
    /// Reads a caller-owned PDF window in place after enforcing the configured input budget.
    /// </summary>
    internal static PdfDocumentSource FromBorrowedMemory(ReadOnlyMemory<byte> pdf, PdfLoadOptions? options) {
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        ValidateLength(pdf.Length, effectiveOptions);
        return new PdfDocumentSource(pdf, effectiveOptions, borrowed: true);
    }

    /// <summary>Snapshots caller-owned bytes after enforcing the configured input budget.</summary>
    internal static PdfDocumentSource FromCallerBytes(byte[] bytes, PdfLoadOptions? options) {
        Guard.NotNull(bytes, nameof(bytes));
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        ValidateLength(bytes.LongLength, effectiveOptions);
        return new PdfDocumentSource((byte[])bytes.Clone(), effectiveOptions);
    }

    /// <summary>Adopts an internal operation result without copying it again.</summary>
    internal static PdfDocumentSource FromOwnedBytes(byte[] bytes, PdfLoadOptions? options) {
        Guard.NotNull(bytes, nameof(bytes));
        return FromOwnedMemory(bytes, options);
    }

    internal static PdfDocumentSource FromOwnedMemory(ReadOnlyMemory<byte> bytes, PdfLoadOptions? options) {
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        ValidateLength(bytes.Length, effectiveOptions);
        return new PdfDocumentSource(bytes, effectiveOptions);
    }

    /// <summary>Adopts canonical clear-text rewrite bytes whose first semantic read can skip arbitrary-input marker discovery.</summary>
    internal static PdfDocumentSource FromOwnedRewrittenBytes(byte[] bytes, PdfLoadOptions? options) {
        Guard.NotNull(bytes, nameof(bytes));
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        ValidateLength(bytes.LongLength, effectiveOptions);
        return new PdfDocumentSource(bytes, effectiveOptions, canonicalRewrittenOutput: true);
    }

    /// <summary>Adopts canonical clear-text rewrite bytes whose read settings are measured when something first reads them.</summary>
    internal static PdfDocumentSource FromOwnedRewrittenBytes(byte[] bytes, Func<PdfLoadOptions> createOptions) =>
        new(bytes, createOptions);

    /// <summary>Adopts internal bytes and the canonical parse that validated them; read settings are measured when first used.</summary>
    internal static PdfDocumentSource FromOwnedBytes(byte[] bytes, Func<PdfLoadOptions> createOptions, PdfReadDocument readDocument) =>
        new(bytes, createOptions, readDocument);

    /// <summary>Adopts internal bytes together with the canonical parse that already validated them.</summary>
    internal static PdfDocumentSource FromOwnedBytes(
        byte[] bytes,
        PdfLoadOptions? options,
        PdfReadDocument readDocument) {
        Guard.NotNull(bytes, nameof(bytes));
        Guard.NotNull(readDocument, nameof(readDocument));
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        ValidateLength(bytes.LongLength, effectiveOptions);
        return new PdfDocumentSource(bytes, effectiveOptions, readDocument);
    }

    internal static PdfDocumentSource FromSeekableStream(Stream stream, long? length, PdfLoadOptions? options,
        CancellationToken cancellationToken) =>
        FromSeekableStream(stream, length, PdfLoadOptions.Resolve(options).Clone(), ownsSource: false, cancellationToken);

    internal static PdfDocumentSource FromSeekablePath(string path, PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        cancellationToken.ThrowIfCancellationRequested();
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options).Clone();
        string fullPath = Path.GetFullPath(path);
        FileStream? file = OfficeStableFileRead.TryOpen(fullPath);
        if (file is null) {
            PdfDocumentSource snapshot = FromPath(fullPath, effectiveOptions, cancellationToken);
            _ = snapshot.Read(cancellationToken: cancellationToken);
            return snapshot;
        }
        return FromSeekableStream(file, length: null, effectiveOptions, ownsSource: true, cancellationToken);
    }

    private static PdfDocumentSource FromSeekableStream(Stream stream, long? length, PdfLoadOptions options,
        bool ownsSource, CancellationToken cancellationToken) {
        Guard.NotNull(stream, nameof(stream));
        PdfSeekableInput? input = null;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            if (!stream.CanRead || !stream.CanSeek)
                throw new ArgumentException("The PDF stream must be readable and seekable.", nameof(stream));
            long start = stream.Position;
            input = new PdfSeekableInput(stream, start, length ?? stream.Length - start, options.Limits, ownsSource);
            PdfReadDocument opened = PdfReadDocument.OpenSeekable(input, options, cancellationToken);
            return new PdfDocumentSource(input, options, opened);
        } catch {
            if (input is not null) input.Dispose();
            else if (ownsSource) stream.Dispose();
            throw;
        }
    }

    /// <summary>Reads and owns one bounded file snapshot.</summary>
    internal static PdfDocumentSource FromPath(string path, PdfLoadOptions? options) =>
        FromPath(path, options, CancellationToken.None);

    /// <summary>Reads and owns one bounded file snapshot with cooperative cancellation.</summary>
    internal static PdfDocumentSource FromPath(
        string path,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        cancellationToken.ThrowIfCancellationRequested();
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        string fullPath = Path.GetFullPath(path);
        var file = new FileInfo(fullPath);
        ValidateLength(file.Length, effectiveOptions);

        using var stream = new FileStream(
            fullPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete);
        return FromBoundedStream(stream, effectiveOptions, cancellationToken);
    }

    /// <summary>
    /// Reads and owns one bounded stream snapshot. Seekable streams are read from the beginning and restored.
    /// </summary>
    internal static PdfDocumentSource FromStream(Stream stream, PdfLoadOptions? options, CancellationToken cancellationToken = default) {
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        return FromBoundedStream(stream, effectiveOptions, cancellationToken);
    }

    /// <summary>
    /// Reads and owns one bounded stream snapshot from the caller's current position.
    /// </summary>
    internal static PdfDocumentSource FromRemainingStream(Stream stream, PdfLoadOptions? options) =>
        FromRemainingStream(stream, options, CancellationToken.None);

    /// <summary>
    /// Reads and owns one bounded stream snapshot from the caller's current position with cooperative cancellation.
    /// </summary>
    internal static PdfDocumentSource FromRemainingStream(
        Stream stream,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(stream, nameof(stream));
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
        cancellationToken.ThrowIfCancellationRequested();
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        long limit = effectiveOptions.Limits.MaxInputBytes;
        try {
            byte[] bytes = OfficeStreamReader.ReadRemainingBytes(stream, cancellationToken, limit);
            return FromOwnedBytes(bytes, effectiveOptions);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw CreateInputLimitException(stream, limit, remainingOnly: true);
        }
    }

    /// <summary>Asynchronously reads and owns one bounded file snapshot.</summary>
    internal static async Task<PdfDocumentSource> FromPathAsync(
        string path,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNullOrWhiteSpace(path, nameof(path));
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        string fullPath = Path.GetFullPath(path);
        var file = new FileInfo(fullPath);
        ValidateLength(file.Length, effectiveOptions);

        using var stream = new FileStream(
            fullPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete,
            81920,
            useAsync: true);
        return await FromBoundedStreamAsync(stream, effectiveOptions, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Asynchronously reads and owns one bounded stream snapshot. Seekable streams are read from the beginning and restored.
    /// </summary>
    internal static Task<PdfDocumentSource> FromStreamAsync(
        Stream stream,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options);
        return FromBoundedStreamAsync(stream, effectiveOptions, cancellationToken);
    }

    /// <summary>Returns the cached canonical parse or a one-off parse for explicit override settings.</summary>
    internal PdfReadDocument Read(
        PdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options is not null && !ReferenceEquals(options, Options) && ReferenceEquals(options, _artifactTextOptions)) {
            return _artifactTextReadCache.GetOrCreate(this, static (source, token) => source.Parse(source._artifactTextOptions!, token),
                cancellationToken);
        }

        if (options is not null && !ReferenceEquals(options, Options)) {
            return Parse(options, cancellationToken);
        }

        return _readCache.GetOrCreate(this, static (source, token) => source.ParseCanonical(token), cancellationToken);
    }

    private PdfReadDocument Parse(PdfLoadOptions options, CancellationToken cancellationToken) {
        if (_seekable is not null) {
            return PdfReadDocument.OpenSeekable(_seekable, options, cancellationToken);
        }

        return _canonicalRewrittenOutput
            ? PdfReadDocument.OpenRewrittenOutput(Bytes, options, cancellationToken)
            : PdfReadDocument.OpenBorrowed(_bytes, options, detachOutputIntentProfiles: _borrowed, cancellationToken);
    }

    private PdfReadDocument ParseCanonical(CancellationToken cancellationToken) {
        _readFailure?.Throw();
        try {
            return Parse(Options, cancellationToken);
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            // A caller's cancellation must not poison the reusable source cache.
            throw;
        } catch (Exception exception) {
            _readFailure = ExceptionDispatchInfo.Capture(exception);
            throw;
        }
    }

    /// <summary>
    /// Throws when the opened input cannot be read: its password or certificate is missing or wrong, it exceeds a read
    /// limit, or it holds no readable PDF. <see cref="PdfDocument.Preflight(byte[], PdfLoadOptions?)"/> examines such input.
    /// </summary>
    internal void ThrowIfUnreadable() {
        _readFailure?.Throw();
        PdfReadDocument document = Read();
        if (document.Pages.Count > 0) return;
        if (document.CatalogDictionary is null)
            throw PdfInvalidFile.Create("no-document-catalog", "The PDF contains neither a document catalog nor any page and cannot be opened.");
        // An intact PDF may hold no pages. One whose page tree is broken or cut off has lost them.
        if (document.RepairReport.HasLostPages)
            throw PdfInvalidFile.Create("no-readable-page", "The PDF is damaged or incomplete and no page could be recovered from it.");
    }

    /// <summary>What the lenient reader repaired.</summary>
    internal IReadOnlyList<PdfRepairDiagnostic> ReadRepairs() => Read().RepairReport.Diagnostics;

    /// <summary>
    /// Captures the opened artifact while priming and reusing the source's canonical parse.
    /// Invalid input still produces size and on-demand hash evidence and caches the parse failure.
    /// </summary>
    internal PdfArtifactInfo CaptureArtifact(CancellationToken cancellationToken = default) {
        int? pageCount = PrimeRead(cancellationToken);

        // Pipeline evidence can outlive the document and the caller's input lease.
        if (_seekable is not null) {
            using var hashing = new PdfPipelineHashingStream(Stream.Null);
            _seekable.CopyTo(hashing, cancellationToken);
            return hashing.Complete(pageCount);
        }
        return _borrowed
            ? PdfArtifactInfo.CaptureKnownPageCount(_bytes, pageCount, cancellationToken)
            : PdfArtifactInfo.CaptureOwnedKnownPageCount(_bytes, pageCount);
    }

    /// <summary>Parses the source into its cache and returns the page count, or null when it cannot be read.</summary>
    internal int? PrimeRead(CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        try {
            return Read(cancellationToken: cancellationToken).Pages.Count;
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            throw;
        } catch {
            // Artifact identity remains useful even when the canonical parse fails, and the failure is kept.
            return null;
        }
    }

    private static PdfDocumentSource FromBoundedStream(Stream stream, PdfLoadOptions options) =>
        FromBoundedStream(stream, options, CancellationToken.None);

    private static PdfDocumentSource FromBoundedStream(
        Stream stream,
        PdfLoadOptions options,
        CancellationToken cancellationToken) {
        Guard.NotNull(stream, nameof(stream));
        long limit = options.Limits.MaxInputBytes;
        try {
            byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, limit);
            return FromOwnedBytes(bytes, options);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw CreateInputLimitException(stream, limit);
        }
    }

    private static async Task<PdfDocumentSource> FromBoundedStreamAsync(
        Stream stream,
        PdfLoadOptions options,
        CancellationToken cancellationToken) {
        Guard.NotNull(stream, nameof(stream));
        long limit = options.Limits.MaxInputBytes;
        try {
            byte[] bytes = await OfficeStreamReader
                .ReadAllBytesAsync(stream, cancellationToken, limit)
                .ConfigureAwait(false);
            return FromOwnedBytes(bytes, options);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw CreateInputLimitException(stream, limit);
        }
    }

    private static void ValidateLength(long length, PdfLoadOptions options) {
        options.Limits.Validate();
        if (length > options.Limits.MaxInputBytes) {
            throw PdfReadLimit.InputTooLarge(options.Limits.MaxInputBytes, length);
        }
    }

    private static OfficeLimitExceededException CreateInputLimitException(Stream stream, long limit, bool remainingOnly = false) {
        long actual = limit + 1;
        if (stream.CanSeek) {
            try {
                actual = Math.Max(actual, remainingOnly ? stream.Length - stream.Position : stream.Length);
            } catch (NotSupportedException) {
                // The bounded reader already proved the limit was exceeded.
            }
        }

        return PdfReadLimit.InputTooLarge(limit, actual);
    }

    private sealed class StructuralMarkerSnapshot {
        internal StructuralMarkerSnapshot(PdfReadLimits limits, PdfStructuralMarkerCounts counts) {
            Limits = limits;
            Counts = counts;
        }

        internal PdfReadLimits Limits { get; }

        internal PdfStructuralMarkerCounts Counts { get; }
    }
}
