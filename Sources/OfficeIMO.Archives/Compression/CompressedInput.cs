namespace OfficeIMO.Archives.Compression;

/// <summary>Admits the input of a single-stream decoder (Zstandard, xz, lzip) against the input limits. Seekable input is
/// read through a view bounded to the bytes present when decoding starts; nonseekable input is snapshotted through its
/// end first.</summary>
internal sealed class CompressedInput : IDisposable {
    private readonly Stream _source;
    private readonly Stream? _snapshot;
    private readonly Stream? _view;
    private readonly long _start;

    private CompressedInput(Stream source, Stream? snapshot, Stream? view, long start) {
        _source = source;
        _snapshot = snapshot;
        _view = view;
        _start = start;
    }

    /// <summary>The admitted input, positioned at its first byte.</summary>
    internal Stream Stream => _snapshot ?? _view!;

    /// <summary>Rejects streams that cannot be used before anything is charged.</summary>
    internal static void CheckStreams(Stream source, Stream destination) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        if (!source.CanRead) throw new ArgumentException("The source must be readable.", nameof(source));
        if (!destination.CanWrite) throw new ArgumentException("The destination must be writable.", nameof(destination));
        if (ReferenceEquals(source, destination)) throw new ArgumentException("The source and destination must be different streams.", nameof(destination));
    }

    /// <summary>Reads <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/> once, so a callback that changes the options
    /// mid-decode cannot split validation from use.</summary>
    internal static long MaxWindow(ArchiveDecompressionOptions options) {
        long maxWindow = options.MaxWindowBytes;
        if (maxWindow <= 0) throw new ArgumentOutOfRangeException(nameof(options), "MaxWindowBytes must be positive.");
        return maxWindow;
    }

    internal static CompressedInput Open(Stream source, ArchiveLimits limits, string formatName, CancellationToken cancellationToken) {
        if (!source.CanSeek) return new CompressedInput(source, ArchiveFormatReader.Snapshot(source, limits, cancellationToken), null, 0);
        // The length is read once, so the start and the admitted range agree even if the source changes meanwhile, and
        // bytes appended later are never decoded.
        long end = source.Length;
        // A position past the end, which MemoryStream allows, is empty input like a position at the end.
        long start = Math.Min(source.Position, end);
        return new CompressedInput(source, null, Admit(source, start, end - start, limits, formatName, cancellationToken), start);
    }

    /// <summary>Leaves a seekable source at the end of the admitted bytes, which a successful decode consumes in full.</summary>
    internal void Complete() {
        if (_view != null) _source.Position = _start + _view.Length;
    }

    public void Dispose() {
        _snapshot?.Dispose();
        _view?.Dispose();
    }

    private static Stream Admit(Stream source, long start, long length, ArchiveLimits limits, string formatName,
        CancellationToken cancellationToken) {
        // Measuring the source can request cancellation; report that rather than a limit the measured length would break.
        cancellationToken.ThrowIfCancellationRequested();
        ArchiveLimits.Check(length, limits.Input, nameof(ArchiveDecompressionOptions.MaxInputBytes));
        Stream view;
        try {
            // Opening the view validates the range, so a source that shrank since it was measured is charged nothing.
            view = new OfficeIMO.Core.Internal.SeekableReadWindowStream(source, start, length, cancellationToken: cancellationToken);
        } catch (ArgumentOutOfRangeException) {
            // Measuring the source again can request cancellation; report that rather than the shrink.
            cancellationToken.ThrowIfCancellationRequested();
            throw new ArchiveCorruptionException(formatName, 0, $"the {length} bytes of input measured when decoding started");
        }
        try {
            // Nothing is charged once cancellation has arrived.
            cancellationToken.ThrowIfCancellationRequested();
            limits.Operation.AdmitInput(length);
            return view;
        } catch {
            view.Dispose();
            throw;
        }
    }
}
