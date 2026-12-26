namespace OfficeIMO.Core.Internal;

internal static partial class OfficeDeflateStreamValidator {
    /// <summary>Validates the remaining seekable stream with bounded buffering and restores its position.</summary>
    internal static bool TryValidateExact(Stream source, long maximumOutputBytes, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead || !source.CanSeek || maximumOutputBytes < 0) return false;
        long position = source.Position;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            long count = source.Length - position;
            if (count < 0) return false;
            using var reader = new DeflateBitReader(source, count);
            return TryValidateExact(reader, count, maximumOutputBytes, out _, cancellationToken);
        } finally {
            source.Position = position;
        }
    }

    /// <summary>Validates one complete Deflate stream that starts at the current position of a seekable stream and may be
    /// followed by other data, as in gzip members. Reports its compressed length and decoded size, then restores the position.
    /// When the stream is invalid, the counts cover the bytes examined and produced before the failure, so callers can
    /// charge that work.</summary>
    internal static bool TryMeasure(Stream source, long count, long maximumOutputBytes, out long consumedBytes, out long outputBytes,
        out bool outputLimitExceeded, CancellationToken cancellationToken = default) =>
        TryMeasure(source, count, maximumOutputBytes, long.MaxValue, out consumedBytes, out outputBytes, out outputLimitExceeded, out _, cancellationToken);

    /// <summary>Measures like the overload above and also stops when the compressed and decoded bytes together exceed
    /// <paramref name="maximumWorkBytes"/>. No more than that is read from the source, also when blocks decode to nothing.
    /// The counts are set as well when the source or a cancellation throws.</summary>
    internal static bool TryMeasure(Stream source, long count, long maximumOutputBytes, long maximumWorkBytes, out long consumedBytes,
        out long outputBytes, out bool outputLimitExceeded, out bool workLimitExceeded, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        consumedBytes = 0; outputBytes = 0; outputLimitExceeded = workLimitExceeded = false;
        if (!source.CanRead || !source.CanSeek || maximumOutputBytes < 0 || maximumWorkBytes < 0 || count < 0) return false;
        long position = source.Position;
        try {
            cancellationToken.ThrowIfCancellationRequested();
            count = Math.Min(count, source.Length - position);
            using var reader = new DeflateBitReader(source, Math.Min(count, maximumWorkBytes)) { MaximumWork = maximumWorkBytes, SourceBytes = count };
            try {
                bool valid = TryValidateStream(reader, maximumOutputBytes, out outputLimitExceeded, out outputBytes, cancellationToken);
                // Input that was only cut off by the work limit isn't truncated. Damage in front of the cut is still damage.
                workLimitExceeded = reader.WorkExceeded || reader.NeededMore && maximumWorkBytes < count;
                return valid;
            } finally {
                consumedBytes = reader.ConsumedBytes;
            }
        } finally {
            source.Position = position;
        }
    }
}
