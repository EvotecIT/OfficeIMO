namespace OfficeIMO.Drawing;

/// <summary>Coordinates an encoded-byte ceiling across one or more concurrent image encoders.</summary>
internal sealed class OfficeImageExportEncodingBudget {
    private readonly SemaphoreSlim _serializedEncodingGate = new SemaphoreSlim(1, 1);
    private long _usedBytes;

    internal OfficeImageExportEncodingBudget(long maximumBytes) {
        ArgumentOutOfRangeException.ThrowIfLessThan(maximumBytes, 1L);
        MaximumBytes = maximumBytes;
    }

    internal long MaximumBytes { get; }

    /// <summary>Snapshots the remaining ceiling for early rejection of known-length output.</summary>
    /// <remarks>Concurrent encoders still reserve each write atomically through <see cref="Reserve"/>.</remarks>
    internal long RemainingBytes => MaximumBytes - Volatile.Read(ref _usedBytes);

    internal byte[] EncodeWithinRemainingBudget(
        Func<long, byte[]> encoder,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(encoder);
        cancellationToken.ThrowIfCancellationRequested();
        _serializedEncodingGate.Wait(cancellationToken);
        try {
            cancellationToken.ThrowIfCancellationRequested();
            long used = Volatile.Read(ref _usedBytes);
            long remaining = MaximumBytes - used;
            if (remaining < 1L) {
                throw OfficeImageBatchLimit.Exceeded(
                    nameof(OfficeImageExportOptions.MaxOutputBytes),
                    used == long.MaxValue ? long.MaxValue : used + 1L,
                    MaximumBytes);
            }
            byte[] bytes;
            try {
                bytes = encoder(remaining);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.ImageExportBatch) {
                long attempted = exception.Actual ?? remaining;
                long actual = used > long.MaxValue - attempted ? long.MaxValue : used + attempted;
                throw OfficeImageBatchLimit.Exceeded(
                    nameof(OfficeImageExportOptions.MaxOutputBytes),
                    actual,
                    MaximumBytes);
            }
            cancellationToken.ThrowIfCancellationRequested();
            Reserve(bytes.Length);
            return bytes;
        } finally {
            _serializedEncodingGate.Release();
        }
    }

    internal void Reserve(int byteCount) {
        ArgumentOutOfRangeException.ThrowIfNegative(byteCount);
        if (byteCount == 0) return;

        while (true) {
            long current = Volatile.Read(ref _usedBytes);
            long actual = current > long.MaxValue - byteCount
                ? long.MaxValue
                : current + byteCount;
            if (actual > MaximumBytes) {
                throw OfficeImageBatchLimit.Exceeded(
                    nameof(OfficeImageExportOptions.MaxOutputBytes),
                    actual,
                    MaximumBytes);
            }
            if (Interlocked.CompareExchange(ref _usedBytes, actual, current) == current) return;
        }
    }

    /// <summary>Returns bytes reserved for output that was rejected afterwards, so later outputs can use them.</summary>
    internal void Release(long byteCount) {
        ArgumentOutOfRangeException.ThrowIfNegative(byteCount);
        if (byteCount > 0) Interlocked.Add(ref _usedBytes, -byteCount);
    }
}
