using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

/// <summary>Bounds metadata rewrite output, retained inputs, backing growth, and final array materialization.</summary>
internal sealed class OfficeMetadataRewriteStream : OfficeBoundedMemoryStream {
    private long _retainedBytes;
    private readonly CancellationToken _token;

    internal OfficeMetadataRewriteStream(long retainedBytes, int capacityHint, CancellationToken token,
        int maximumBytes = OfficeRasterGuards.MaxEncodedBytes)
        : base(maximumBytes, ValidateInitialCapacity(retainedBytes, capacityHint, maximumBytes)) {
        _retainedBytes = retainedBytes;
        _token = token;
    }

    public override void Write(byte[] buffer, int offset, int count) {
        _token.ThrowIfCancellationRequested();
        EnsurePeak(count);
        base.Write(buffer, offset, count);
    }
    public override void WriteByte(byte value) { _token.ThrowIfCancellationRequested(); EnsurePeak(1); base.WriteByte(value); }
#if NET8_0_OR_GREATER
    public override void Write(ReadOnlySpan<byte> buffer) { _token.ThrowIfCancellationRequested(); EnsurePeak(buffer.Length); base.Write(buffer); }
#endif
    public override byte[] ToArray() {
        _token.ThrowIfCancellationRequested();
        // A stream that was given its exact length hands its array over instead of copying it.
        if (Length == Capacity && TryGetBuffer(out ArraySegment<byte> written) && written.Offset == 0) return written.Array!;
        if (!FitsPeak(0, materialize: true)) throw new CopyTooLargeException(checked((int)Length));
        return base.ToArray();
    }
    internal void CheckTransientBytes(long bytes) {
        if (bytes < 0L || checked(_retainedBytes + OfficeRasterOutput.GetMemoryStreamBackingBytes(this) + bytes + 24L) > OfficeRasterGuards.MaxDecodedBytes) throw new ArgumentException("Metadata rewriting exceeds the managed working-set limit.");
    }
    internal void AddRetainedBytes(long bytes) { CheckTransientBytes(bytes); _retainedBytes = checked(_retainedBytes + bytes); }
    private bool FitsPeak(long appendedBytes, bool materialize = false) =>
        checked(_retainedBytes + OfficeRasterOutput.GetMemoryStreamSingleWritePeakBytes(this, appendedBytes, materialize)) <= OfficeRasterGuards.MaxDecodedBytes;
    private void EnsurePeak(long appendedBytes) {
        if (!FitsPeak(appendedBytes)) throw new ArgumentException("Metadata rewriting exceeds the managed working-set limit.");
    }
    private static int ValidateInitialCapacity(long retainedBytes, int hint, int maximumBytes) {
        if (retainedBytes < 0 || hint < 0) throw new ArgumentOutOfRangeException(nameof(retainedBytes));
        int capacity = Math.Min(hint, maximumBytes);
        if (checked(retainedBytes + capacity + 24L) > OfficeRasterGuards.MaxDecodedBytes) throw new ArgumentException("Metadata rewriting exceeds the managed working-set limit.");
        return capacity;
    }

    /// <summary>The finished output has no room for its last copy. Writing it again into an array of exactly this length needs none.</summary>
    internal sealed class CopyTooLargeException : ArgumentException {
        internal CopyTooLargeException(int length) : base("Metadata rewriting exceeds the managed working-set limit.") => ExactLength = length;
        internal int ExactLength { get; }
    }
}
