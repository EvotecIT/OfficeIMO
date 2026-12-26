using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed class PstAttachmentContentSource : IEmailContentSource {
    private readonly PstHeap _heap;
    private readonly uint _hnid;
    private readonly long _maximumBytes;
    private readonly long _reservedBytes;
    private readonly PstAttachmentAggregateBudget _aggregateBudget;
    private readonly EmailStoreSessionLifetime _lifetime;
    private readonly object _gate = new object();
    private long _maximumObservedBytes;

    internal PstAttachmentContentSource(PstHeap heap, uint hnid, long? length, long reservedBytes,
        long maximumBytes, PstAttachmentAggregateBudget aggregateBudget,
        EmailStoreSessionLifetime lifetime) {
        _heap = heap ?? throw new ArgumentNullException(nameof(heap));
        _hnid = hnid;
        Length = length;
        _maximumBytes = maximumBytes;
        _reservedBytes = reservedBytes;
        _aggregateBudget = aggregateBudget ?? throw new ArgumentNullException(nameof(aggregateBudget));
        _lifetime = lifetime ?? throw new ArgumentNullException(nameof(lifetime));
    }

    public long? Length { get; }

    public Stream OpenRead() {
        _lifetime.ThrowIfDisposed();
        long streamBytes = 0;
        return new PstBlockReadStream(
            () => _heap.EnumerateHnidBlocks(_hnid, _maximumBytes,
                nameof(EmailStoreReaderOptions.MaxAttachmentBytes)), _lifetime,
            bytesRead => {
                streamBytes = checked(streamBytes + bytesRead);
                ObserveBytes(streamBytes);
            });
    }

    public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult(OpenRead());
    }

    private void ObserveBytes(long observedBytes) {
        lock (_gate) {
            if (observedBytes > _maximumBytes) {
                throw EmailStoreLimit.Exceeded(
                    nameof(EmailStoreReaderOptions.MaxAttachmentBytes),
                    observedBytes, _maximumBytes);
            }
            if (observedBytes <= _maximumObservedBytes) return;
            long previousCharged = Math.Max(_reservedBytes, _maximumObservedBytes);
            long nextCharged = Math.Max(_reservedBytes, observedBytes);
            _aggregateBudget.Add(nextCharged - previousCharged);
            _maximumObservedBytes = observedBytes;
        }
    }
}

internal sealed class PstAttachmentAggregateBudget {
    private readonly long _maximumBytes;
    private readonly object _gate = new object();
    private readonly long _maximumMetadataBytes;
    private readonly long _maximumStructureBytes;
    private long _totalBytes;
    private long _metadataBytes;
    private long _structureBytes;
    private long _tableBytes;

    /// <summary>
    /// Attachments and recipient tables of one item can point to the same blocks, so a small file could repeat them
    /// without end. Real ones together hold no more than the file does.
    /// </summary>
    internal PstAttachmentAggregateBudget(long maximumBytes, long maximumMetadataBytes, long streamLength) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumBytes);
        _maximumBytes = maximumBytes;
        _maximumMetadataBytes = Math.Max(maximumMetadataBytes, streamLength);
        _maximumStructureBytes = streamLength + 65536L;
    }

    /// <summary>Counts what was read about an item's attachments and recipients, apart from attachment content.</summary>
    internal void AddMetadata(long bytes) {
        _metadataBytes += bytes;
        if (_metadataBytes > _maximumMetadataBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes),
                _metadataBytes, _maximumMetadataBytes);
        }
    }

    internal void AddMetadata(IEnumerable<MapiProperty> properties) =>
        AddMetadata(properties.Sum(static property => property.RawData?.LongLength ?? 0));

    /// <summary>Counts a recipient table before it is read. Its values count as metadata as well once they are read.</summary>
    internal void AddTable(long bytes) {
        _tableBytes += bytes;
        if (_tableBytes > _maximumMetadataBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes),
                _tableBytes, _maximumMetadataBytes);
        }
    }

    /// <summary>Counts subnodes and table rows, each of which takes at least eight bytes of the file.</summary>
    internal void AddStructures(int count) {
        _structureBytes += count * 8L;
        if (_structureBytes > _maximumStructureBytes) {
            throw new InvalidDataException("A PST item refers to more structures than the file can hold.");
        }
    }

    internal void Add(long bytes) {
        ArgumentOutOfRangeException.ThrowIfNegative(bytes);
        if (bytes == 0) return;
        lock (_gate) {
            if (bytes > _maximumBytes - _totalBytes) {
                long actual = bytes > long.MaxValue - _totalBytes
                    ? long.MaxValue
                    : _totalBytes + bytes;
                throw EmailStoreLimit.Exceeded(
                    nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes),
                    actual, _maximumBytes);
            }
            _totalBytes += bytes;
        }
    }
}
