using System.Buffers;
using static OfficeIMO.Email.Store.PstAllocationMapLayout;

namespace OfficeIMO.Email.Store;

internal sealed class PstWriterFile : IDisposable {
    private const int HeaderLength = 564;
    private const int PageSize = 512;
    private const int PageDataLength = 496;
    private const int BlockTrailerLength = 16;
    private const int MaximumBlockPayload = 8176;
    private const long FirstDataOffset = FirstPmapOffset + PageSize;

    private readonly PstWriterOutputFile _output;
    private readonly PstWriterBlockJournal _blocks;
    private readonly PstWriterAllocationMap _allocationMap;
    private readonly string _indexPrefix;
    private readonly uint[] _maximumSubnodeNidIndexes = new uint[32];
    private readonly byte[] _allocation = new byte[MaximumBlockPayload + BlockTrailerLength];
    private readonly byte[] _page = new byte[PageSize];
    private long _nextOffset = FirstDataOffset;
    // Derived cursors are reconstructed once from the allocation horizon on resume.
    private long _nextAmapOffset = FirstAmapOffset;
    private long _nextPmapOffset = FirstPmapOffset;
    private long _nextFmapOffset = FirstFmapOffset;
    private long _nextFpmapOffset = FirstFpmapOffset;
    private ulong _nextBlockBid = 0x100;
    private ulong _nextPageBid = 0x100;
    private bool _finalized;
    private long? _rollbackBlockCount;
    private readonly List<ulong> _rollbackReferences = new List<ulong>();

    internal PstWriterFile(string path) : this(path, null) { }

    internal PstWriterFile(string path, PstWriterFileCheckpoint? checkpoint) {
        bool resume = checkpoint.HasValue;
        _indexPrefix = path;
        _output = new PstWriterOutputFile(path, resume);
        _blocks = new PstWriterBlockJournal(string.Concat(_indexPrefix, ".blocks"),
            resume, checkpoint?.BlockCount ?? 0);
        string allocationMapPath = string.Concat(_indexPrefix, ".amap");
        if (resume) PstWriterWorkingFile.TryDelete(allocationMapPath);
        _allocationMap = new PstWriterAllocationMap(allocationMapPath);
        if (checkpoint.HasValue) {
            PstWriterFileCheckpoint state = checkpoint.Value;
            if (_output.Length < state.StreamLength || state.NextOffset < FirstDataOffset) {
                throw new InvalidDataException("The checkpointed PST working file is truncated.");
            }
            _output.SetLength(state.StreamLength);
            _nextOffset = state.NextOffset;
            _nextBlockBid = state.NextBlockBid;
            _nextPageBid = state.NextPageBid;
            RegisterMapPagesThrough(_nextOffset);
            bool rebuildReferenceCounts = _blocks.PrepareLegacyReferenceCountMigration();
            foreach (PstWriterBlock block in _blocks.ReadAll()) {
                RegisterAllocation(block.Offset,
                    PstBinary.Align(block.Length + BlockTrailerLength, 64));
            }
            bool rebuildNidIndexes = state.MaximumSubnodeNidIndexes == null;
            if (!rebuildNidIndexes) {
                Array.Copy(state.MaximumSubnodeNidIndexes!, _maximumSubnodeNidIndexes,
                    _maximumSubnodeNidIndexes.Length);
            }
            if (rebuildReferenceCounts || rebuildNidIndexes) {
                RebuildInternalBlockState(rebuildReferenceCounts, rebuildNidIndexes);
            }
            if (rebuildReferenceCounts) _blocks.CompleteLegacyReferenceCountMigration();
        } else {
            _output.SetLength(FirstDataOffset);
            RegisterMapPagesThrough(FirstDataOffset);
        }
    }

    internal ulong NextBlockBid => _nextBlockBid;

    internal ulong NextPageBid => _nextPageBid;

    internal long Length => _output.Length;

    /// <summary>Where the next block or page is allocated, the end of the data written so far.</summary>
    internal long DataEnd => _nextOffset;

    internal long BlockCount => _blocks.Count;

    /// <summary>
    /// Records the allocation state so that everything written after it can be taken back with <see cref="RollBack"/>.
    /// Only one rollback point is open at a time.
    /// </summary>
    internal PstWriterRollbackPoint CaptureRollbackPoint() {
        if (_rollbackBlockCount.HasValue) throw new InvalidOperationException("A PST rollback point is already open.");
        _rollbackBlockCount = _blocks.Count;
        _rollbackReferences.Clear();
        return new PstWriterRollbackPoint(_output.Length, _nextOffset, _nextAmapOffset, _nextPmapOffset,
            _nextFmapOffset, _nextFpmapOffset, _nextBlockBid, _nextPageBid, _blocks.Count,
            (uint[])_maximumSubnodeNidIndexes.Clone());
    }

    /// <summary>Keeps everything written since the rollback point.</summary>
    internal void ReleaseRollbackPoint() {
        _rollbackBlockCount = null;
        _rollbackReferences.Clear();
    }

    /// <summary>Takes back every block, reference and allocation made since the rollback point.</summary>
    internal void RollBack(PstWriterRollbackPoint point) {
        if (_finalized) throw new InvalidOperationException("A finalized PST file cannot be rolled back.");
        for (int index = _rollbackReferences.Count - 1; index >= 0; index--) {
            _blocks.RemoveReference(_rollbackReferences[index]);
        }
        _blocks.Truncate(point.BlockCount);
        _allocationMap.ClearFrom(point.NextOffset);
        _output.SetLength(point.StreamLength);
        _nextOffset = point.NextOffset;
        _nextAmapOffset = point.NextAmapOffset;
        _nextPmapOffset = point.NextPmapOffset;
        _nextFmapOffset = point.NextFmapOffset;
        _nextFpmapOffset = point.NextFpmapOffset;
        _nextBlockBid = point.NextBlockBid;
        _nextPageBid = point.NextPageBid;
        Array.Copy(point.MaximumSubnodeNidIndexes, _maximumSubnodeNidIndexes, _maximumSubnodeNidIndexes.Length);
        ReleaseRollbackPoint();
    }

    internal string CreateTemporaryIndexPath(string kind) => string.Concat(
        _indexPrefix, ".", kind, ".", Guid.NewGuid().ToString("N"));

    /// <summary>Creates a short-lived working file next to the store; the caller disposes it.</summary>
    internal PstWriterWorkingFile CreateTemporary(string kind) =>
        PstWriterWorkingFile.CreateTemporary(string.Concat(_indexPrefix, ".", kind));

    internal PstWriterFileCheckpoint CaptureCheckpoint() {
        _blocks.Flush(durable: true);
        _output.FlushToDisk();
        return new PstWriterFileCheckpoint(_output.Length, _nextOffset,
            _nextBlockBid, _nextPageBid, _blocks.Count, (uint[])_maximumSubnodeNidIndexes.Clone());
    }

    /// <summary>Rejects an older checkpoint before opening its working files for write.</summary>
    internal static void ValidateCheckpointFreeMapReservation(string path, PstWriterFileCheckpoint state) {
        bool checkFreeMap = state.MaximumSubnodeNidIndexes == null && state.NextOffset > FirstFmapOffset;
        bool checkFreePageMap = state.NextOffset > FirstFpmapOffset;
        if (!checkFreeMap && !checkFreePageMap) return;

        foreach (PstWriterBlock block in PstWriterBlockJournal.ReadCheckpoint(
            string.Concat(path, ".blocks"), state.BlockCount)) {
            int length = PstBinary.Align(block.Length + BlockTrailerLength, 64);
            long end = checked(block.Offset + length);
            if (checkFreeMap && FindMapPageOverlap(block.Offset, end, FirstFmapOffset, FmapInterval).HasValue) {
                throw CheckpointMapOverlap("Free Map");
            }
            if (checkFreePageMap && FindMapPageOverlap(block.Offset, end, FirstFpmapOffset, FpmapInterval).HasValue) {
                throw CheckpointMapOverlap("Free Page Map");
            }
        }
    }

    private static NotSupportedException CheckpointMapOverlap(string mapName) =>
        new NotSupportedException(
            $"This PST checkpoint uses space reserved for the {mapName}. Resume it with its original writer or restart the write from the source.");

    internal void RecordSubnodeNid(uint nid) {
        int type = (int)(nid & 0x1F);
        _maximumSubnodeNidIndexes[type] = Math.Max(_maximumSubnodeNidIndexes[type], nid >> 5);
    }

    internal void PreserveOnDispose() => _blocks.PreserveOnDispose();

    internal ulong WriteDataTree(byte[] bytes) {
        ArgumentNullException.ThrowIfNull(bytes);
        return WriteDataTree(bytes, bytes.Length);
    }

    /// <summary>Writes the first <paramref name="count"/> bytes.</summary>
    internal ulong WriteDataTree(byte[] bytes, int count) {
        if (count <= MaximumBlockPayload) return WriteBlock(bytes, 0, count, isInternal: false);
        using (PstWriterDataTreeJournal leaves = NewDataTreeJournal()) {
            for (int offset = 0; offset < count; offset += MaximumBlockPayload) {
                int length = Math.Min(MaximumBlockPayload, count - offset);
                leaves.Add(WriteBlock(bytes, offset, length, isInternal: false), (uint)length);
            }
            return WriteDataTreeIndex(leaves);
        }
    }

    /// <summary>Writes the rest of a stream and returns how long it was.</summary>
    internal ulong WriteDataTree(Stream input, out long length) {
        ArgumentNullException.ThrowIfNull(input);
        if (!input.CanRead) throw new ArgumentException("The PST data source must be readable.", nameof(input));
        length = 0;
        byte[] payload = ArrayPool<byte>.Shared.Rent(MaximumBlockPayload);
        try {
            int count = ReadBlock(input, payload);
            // A value that fits one block has no index, so it needs no journal.
            if (count < MaximumBlockPayload) {
                length = count;
                return WriteBlock(payload, 0, count, isInternal: false);
            }
            using (PstWriterDataTreeJournal leaves = NewDataTreeJournal()) {
                while (count > 0) {
                    length = checked(length + count);
                    if (length > uint.MaxValue) {
                        throw new NotSupportedException("One PST data tree cannot exceed 4 GiB.");
                    }
                    leaves.Add(WriteBlock(payload, 0, count, isInternal: false), (uint)count);
                    count = count < MaximumBlockPayload ? 0 : ReadBlock(input, payload);
                }
                return WriteDataTreeIndex(leaves);
            }
        } finally {
            ArrayPool<byte>.Shared.Return(payload);
        }
    }

    private static int ReadBlock(Stream input, byte[] payload) {
        int total = 0;
        while (total < MaximumBlockPayload) {
            int read = input.Read(payload, total, MaximumBlockPayload - total);
            if (read == 0) break;
            total += read;
        }
        return total;
    }

    internal ulong WriteDataTreeBlocks(IReadOnlyList<byte[]> blocks) {
        ArgumentNullException.ThrowIfNull(blocks);
        if (blocks.Count == 1) return WriteBlock(blocks[0], 0, blocks[0].Length, isInternal: false);
        using (PstWriterDataTreeJournal leaves = NewDataTreeJournal()) {
            ulong total = 0;
            foreach (byte[] payload in blocks) {
                total = checked(total + (uint)payload.Length);
                if (total > uint.MaxValue) throw new NotSupportedException("One PST data tree cannot exceed 4 GiB.");
                leaves.Add(WriteBlock(payload, 0, payload.Length, isInternal: false), checked((uint)payload.Length));
            }
            return WriteDataTreeIndex(leaves);
        }
    }

    private ulong WriteDataTreeIndex(PstWriterDataTreeJournal leaves) {
        const int childrenPerBlock = (MaximumBlockPayload - 8) / 8;
        PstWriterDataTreeJournal current = leaves;
        try {
            for (int level = 1; current.Count > 1; level++) {
                if (level > 2) throw new NotSupportedException("The PST data tree exceeds the Unicode XBLOCK depth.");
                PstWriterDataTreeJournal parents = NewDataTreeJournal();
                try {
                    for (int first = 0; first < current.Count; first += childrenPerBlock) {
                        WriteDataTreeParent(parents, current, first,
                            Math.Min(childrenPerBlock, current.Count - first), level);
                    }
                } catch {
                    parents.Dispose();
                    throw;
                }
                if (!ReferenceEquals(current, leaves)) current.Dispose();
                current = parents;
            }
            return current.Read(0).Bid;
        } finally {
            if (!ReferenceEquals(current, leaves)) current.Dispose();
        }
    }

    private void WriteDataTreeParent(PstWriterDataTreeJournal parents,
        PstWriterDataTreeJournal children, int first, int count, int level) {
        var payload = new byte[8 + count * 8];
        payload[0] = 0x01;
        payload[1] = checked((byte)level);
        EmailBinary.WriteUInt16(payload, 2, count);
        uint childLength = 0;
        for (int index = 0; index < count; index++) {
            PstWriterDataTreeReference child = children.Read(first + index);
            childLength = checked(childLength + child.Length);
            EmailBinary.WriteUInt64(payload, 8 + index * 8, child.Bid);
            AddBlockReference(child.Bid);
        }
        EmailBinary.WriteUInt32(payload, 4, childLength);
        parents.Add(WriteInternalBlock(payload), childLength);
    }

    internal ulong WriteInternalBlock(byte[] payload) => WriteBlock(payload, 0, payload.Length, isInternal: true);

    internal void AddBlockReference(ulong bid) {
        if (bid == 0) return;
        _blocks.AddReference(bid);
        // A reference to a block written before the rollback point has to be taken back with the item.
        if (_rollbackBlockCount.HasValue && (long)(((bid & ~3UL) - 0x100) / 4) < _rollbackBlockCount.Value) {
            _rollbackReferences.Add(bid);
        }
    }

    private void RebuildInternalBlockState(bool rebuildReferenceCounts, bool rebuildNidIndexes) {
        foreach (PstWriterBlock block in _blocks.ReadAll()) {
            if ((block.Bid & 0x02UL) == 0 || block.Length == 0) continue;
            var payload = new byte[block.Length];
            _output.Read(block.Offset, payload);
            switch (payload[0]) {
                case 0x01:
                    if (rebuildReferenceCounts) RebuildDataTreeReferences(payload);
                    break;
                case 0x02:
                    RebuildSubnodeState(payload, rebuildReferenceCounts, rebuildNidIndexes);
                    break;
                default:
                    throw new InvalidDataException("The checkpointed PST contains an unknown internal block type.");
            }
        }
    }

    private void RebuildDataTreeReferences(byte[] payload) {
        if (payload.Length < 8) {
            throw new InvalidDataException("The checkpointed PST XBLOCK is truncated.");
        }
        int count = EmailBinary.ReadUInt16(payload, 2);
        if (payload.Length < 8 + checked(count * 8)) {
            throw new InvalidDataException("The checkpointed PST XBLOCK entries are truncated.");
        }
        for (int index = 0; index < count; index++) {
            AddBlockReference(EmailBinary.ReadUInt64(payload, 8 + index * 8));
        }
    }

    private void RebuildSubnodeState(byte[] payload, bool rebuildReferenceCounts, bool rebuildNidIndexes) {
        if (payload.Length < 8) {
            throw new InvalidDataException("The checkpointed PST subnode block is truncated.");
        }
        int count = EmailBinary.ReadUInt16(payload, 2);
        int entrySize = payload[1] == 0 ? 24 : payload[1] == 1 ? 16 : 0;
        if (entrySize == 0 || payload.Length < 8 + checked(count * entrySize)) {
            throw new InvalidDataException("The checkpointed PST subnode entries are invalid.");
        }
        for (int index = 0; index < count; index++) {
            int offset = 8 + index * entrySize;
            if (entrySize == 24 && rebuildNidIndexes) RecordSubnodeNid(EmailBinary.ReadUInt32(payload, offset));
            if (!rebuildReferenceCounts) continue;
            if (entrySize == 24) {
                AddBlockReference(EmailBinary.ReadUInt64(payload, offset + 8));
                AddBlockReference(EmailBinary.ReadUInt64(payload, offset + 16));
            } else {
                AddBlockReference(EmailBinary.ReadUInt64(payload, offset + 8));
            }
        }
    }

    internal PstWriterTreeRoot WriteNodeTree(IEnumerable<PstWriterNode> sortedNodes, int count) {
        return WriteBTree(sortedNodes, count, leafEntrySize: 32, pageType: 0x81,
            (page, pageOffset, node) => {
                int offset = pageOffset;
                EmailBinary.WriteUInt32(page, offset, node.Nid);
                EmailBinary.WriteUInt64(page, offset + 8, node.DataBid);
                EmailBinary.WriteUInt64(page, offset + 16, node.SubnodeBid);
                EmailBinary.WriteUInt32(page, offset + 24, node.ParentNid);
                AddBlockReference(node.DataBid);
                AddBlockReference(node.SubnodeBid);
                return node.Nid;
            });
    }

    internal PstWriterTreeRoot WriteNodeTree(IReadOnlyList<PstWriterNode> nodes) =>
        WriteNodeTree(nodes.OrderBy(item => item.Nid), nodes.Count);

    internal PstWriterTreeRoot WriteBlockTree() {
        return WriteBTree(_blocks.ReadAll(), checked((int)_blocks.Count),
            leafEntrySize: 24, pageType: 0x80,
            (page, pageOffset, block) => {
                EmailBinary.WriteUInt64(page, pageOffset, block.Bid);
                EmailBinary.WriteUInt64(page, pageOffset + 8, checked((ulong)block.Offset));
                EmailBinary.WriteUInt16(page, pageOffset + 16, block.Length);
                EmailBinary.WriteUInt16(page, pageOffset + 18,
                    checked((ushort)block.ReferenceCount));
                return PstBinary.NormalizeBid(block.Bid);
            });
    }

    internal void FinalizeFile(PstWriterTreeRoot nbt, PstWriterTreeRoot bbt,
        IReadOnlyList<uint> maximumNidIndexes) {
        if (_finalized) throw new InvalidOperationException("The PST file has already been finalized.");
        long dataPosition = Math.Max(_nextOffset, FirstDataOffset);
        long coverageIndex = (dataPosition - 1 - FirstAmapOffset) / AmapInterval;
        long finalLength = checked(FirstAmapOffset + (coverageIndex + 1) * AmapInterval);
        _output.SetLength(finalLength);
        RegisterMapPagesThrough(finalLength);
        long freeBytes = WriteAllocationMaps(finalLength);
        WriteDensityListPage();
        WriteHeader(finalLength, freeBytes, nbt, bbt, maximumNidIndexes);
        _output.FlushToDisk();
        _finalized = true;
    }

    internal void FinalizeFile(PstWriterTreeRoot nbt, PstWriterTreeRoot bbt,
        IReadOnlyCollection<PstWriterNode> nodes) {
        var maximumIndexes = Enumerable.Repeat(0x400U, 32).ToArray();
        maximumIndexes[2] = 0x400;
        maximumIndexes[3] = 0x4000;
        maximumIndexes[4] = 0x10000;
        maximumIndexes[8] = 0x8000;
        foreach (PstWriterNode node in nodes) {
            int type = checked((int)(node.Nid & 0x1F));
            maximumIndexes[type] = Math.Max(maximumIndexes[type], node.Nid >> 5);
        }
        FinalizeFile(nbt, bbt, maximumIndexes);
    }

    public void Dispose() {
        _output.Dispose();
        _blocks.Dispose();
        _allocationMap.Dispose();
    }

    private ulong WriteBlock(byte[] source, int start, int length, bool isInternal) {
        if (length > MaximumBlockPayload) {
            throw new ArgumentOutOfRangeException(nameof(length), "A PST block payload exceeds 8176 bytes.");
        }
        int allocationLength = PstBinary.Align(length + BlockTrailerLength, 64);
        long offset = Allocate(allocationLength, alignment: 64);
        ulong bid = _nextBlockBid | (isInternal ? 0x02UL : 0UL);
        _nextBlockBid = checked(_nextBlockBid + 4);
        int trailerOffset = allocationLength - BlockTrailerLength;
        Buffer.BlockCopy(source, start, _allocation, 0, length);
        Array.Clear(_allocation, length, trailerOffset - length);
        EmailBinary.WriteUInt16(_allocation, trailerOffset, length);
        EmailBinary.WriteUInt16(_allocation, trailerOffset + 2, PstSignature.Compute(offset, bid));
        EmailBinary.WriteUInt32(_allocation, trailerOffset + 4, PstCrc32.Compute(source, start, length));
        EmailBinary.WriteUInt64(_allocation, trailerOffset + 8, bid);
        _output.Write(offset, _allocation, allocationLength);
        _blocks.Add(new PstWriterBlock(bid, offset, length, referenceCount: 1));
        return bid;
    }

    private PstWriterTreeRoot WriteBTree<T>(IEnumerable<T> source, int itemCount,
        int leafEntrySize, byte pageType, Func<byte[], int, T, ulong> writeLeafEntry) {
        int leafCapacity = PageDataLength / leafEntrySize;
        PstWriterPageReferenceJournal current = NewPageReferenceJournal();
        try {
            using (IEnumerator<T> items = source.GetEnumerator()) {
                int remaining = itemCount;
                // An empty tree still has one leaf.
                do {
                    int count = Math.Min(leafCapacity, remaining);
                    byte[] page = ClearedPage();
                    ulong firstKey = 0;
                    for (int index = 0; index < count; index++) {
                        if (!items.MoveNext()) {
                            throw new InvalidDataException("The PST index source ended before its declared count.");
                        }
                        ulong key = writeLeafEntry(page, index * leafEntrySize, items.Current);
                        if (index == 0) firstKey = key;
                    }
                    current.Add(WriteBTreePage(page, firstKey, count, 0, leafEntrySize, pageType));
                    remaining -= count;
                } while (remaining > 0);
                if (items.MoveNext()) {
                    throw new InvalidDataException("The PST index source exceeded its declared count.");
                }
            }

            const int indexEntrySize = 24;
            const int indexCapacity = PageDataLength / indexEntrySize;
            for (int level = 1; current.Count > 1; level++) {
                PstWriterPageReferenceJournal next = NewPageReferenceJournal();
                try {
                    for (int first = 0; first < current.Count; first += indexCapacity) {
                        int count = Math.Min(indexCapacity, current.Count - first);
                        byte[] page = ClearedPage();
                        for (int index = 0; index < count; index++) {
                            PstWriterPageReference child = current.Read(first + index);
                            int offset = index * indexEntrySize;
                            EmailBinary.WriteUInt64(page, offset, child.Key);
                            EmailBinary.WriteUInt64(page, offset + 8, child.Bid);
                            EmailBinary.WriteUInt64(page, offset + 16, checked((ulong)child.Offset));
                        }
                        next.Add(WriteBTreePage(page, EmailBinary.ReadUInt64(page, 0), count, level,
                            indexEntrySize, pageType));
                    }
                } catch {
                    next.Dispose();
                    throw;
                }
                current.Dispose();
                current = next;
            }
            PstWriterPageReference root = current.Read(0);
            return new PstWriterTreeRoot(root.Bid, root.Offset);
        } finally {
            current.Dispose();
        }
    }

    /// <summary>The shared page buffer, emptied. It is written before the next page is built.</summary>
    private byte[] ClearedPage() {
        Array.Clear(_page, 0, _page.Length);
        return _page;
    }

    private PstWriterPageReference WriteBTreePage(byte[] page, ulong firstKey,
        int count, int level, int entrySize, byte pageType) {
        page[488] = checked((byte)count);
        page[489] = checked((byte)(PageDataLength / entrySize));
        page[490] = checked((byte)entrySize);
        page[491] = checked((byte)level);
        long pageOffset = Allocate(PageSize, PageSize);
        ulong pageBid = _nextPageBid;
        _nextPageBid = checked(_nextPageBid + 1);
        WritePageTrailer(page, pageType, pageOffset, pageBid, PstSignature.Compute(pageOffset, pageBid));
        WriteAt(pageOffset, page);
        return new PstWriterPageReference(firstKey, pageBid, pageOffset);
    }

    private PstWriterPageReferenceJournal NewPageReferenceJournal() => new PstWriterPageReferenceJournal(CreateTemporary("btree"));

    private PstWriterDataTreeJournal NewDataTreeJournal() => new PstWriterDataTreeJournal(CreateTemporary("datatree"));

    private long Allocate(int length, int alignment) {
        long candidate = (_nextOffset + alignment - 1) & ~(alignment - 1L);
        while (true) {
            long? reserved = FindReservedPageOverlap(candidate, length);
            if (!reserved.HasValue) break;
            candidate = (reserved.Value + PageSize + alignment - 1) & ~(alignment - 1L);
        }
        _nextOffset = checked(candidate + length);
        RegisterAllocation(candidate, length);
        RegisterMapPagesThrough(_nextOffset);
        return candidate;
    }

    private static long? FindReservedPageOverlap(long offset, int length) {
        long end = checked(offset + length);
        return FindMapPageOverlap(offset, end, FirstAmapOffset, AmapInterval) ??
            FindMapPageOverlap(offset, end, FirstPmapOffset, PmapInterval) ??
            FindMapPageOverlap(offset, end, FirstFmapOffset, FmapInterval) ??
            FindMapPageOverlap(offset, end, FirstFpmapOffset, FpmapInterval);
    }

    private static long? FindMapPageOverlap(long offset, long end, long firstPage, long interval) {
        long page = firstPage + Math.Max(0, (offset - firstPage) / interval) * interval;
        if (offset >= page + PageSize) page += interval;
        return page < end ? page : null;
    }

    private void RegisterMapPagesThrough(long end) {
        while (_nextAmapOffset < end) {
            RegisterAllocation(_nextAmapOffset, PageSize);
            _nextAmapOffset = checked(_nextAmapOffset + AmapInterval);
        }
        while (_nextPmapOffset < end) {
            RegisterAllocation(_nextPmapOffset, PageSize);
            _nextPmapOffset = checked(_nextPmapOffset + PmapInterval);
        }
        while (_nextFmapOffset < end) {
            RegisterAllocation(_nextFmapOffset, PageSize);
            _nextFmapOffset = checked(_nextFmapOffset + FmapInterval);
        }
        while (_nextFpmapOffset < end) {
            RegisterAllocation(_nextFpmapOffset, PageSize);
            _nextFpmapOffset = checked(_nextFpmapOffset + FpmapInterval);
        }
    }

    private void RegisterAllocation(long offset, int length) {
        _allocationMap.Mark(offset, length);
    }

    private long WriteAllocationMaps(long finalLength) {
        long freeBytes = 0;
        long amapIndex = 0;
        for (long amap = FirstAmapOffset; amap < finalLength; amap += AmapInterval, amapIndex++) {
            _allocationMap.Read(amapIndex, _page);
            int allocated = CountBits(_page, PageDataLength);
            freeBytes = checked(freeBytes + (PageDataLength * 8L - allocated) * 64L);
            WritePageTrailer(_page, 0x84, amap, checked((ulong)amap), 0);
            WriteAt(amap, _page);
        }
        WriteDeprecatedMapPages(FirstPmapOffset, PmapInterval, finalLength, 0x83);
        WriteDeprecatedMapPages(FirstFmapOffset, FmapInterval, finalLength, 0x82);
        WriteDeprecatedMapPages(FirstFpmapOffset, FpmapInterval, finalLength, 0x85);
        return freeBytes;
    }

    private void WriteDeprecatedMapPages(long offset, long interval, long finalLength, byte pageType) {
        if (offset >= finalLength) return;
        var page = new byte[PageSize];
        for (int index = 0; index < PageDataLength; index++) page[index] = 0xFF;
        for (; offset < finalLength; offset += interval) {
            WritePageTrailer(page, pageType, offset, checked((ulong)offset), 0);
            WriteAt(offset, page);
        }
    }

    private void WriteDensityListPage() {
        const long densityListOffset = 0x4200;
        var page = new byte[PageSize];
        ulong bid = _nextPageBid;
        _nextPageBid = checked(_nextPageBid + 1);
        WritePageTrailer(page, 0x86, densityListOffset, bid,
            PstSignature.Compute(densityListOffset, bid));
        WriteAt(densityListOffset, page);
    }

    private static int CountBits(byte[] bytes, int count) {
        int result = 0;
        for (int index = 0; index < count; index++) {
            byte value = bytes[index];
            while (value != 0) { result += value & 1; value >>= 1; }
        }
        return result;
    }

    private void WriteHeader(long fileLength, long freeBytes, PstWriterTreeRoot nbt,
        PstWriterTreeRoot bbt, IReadOnlyList<uint> maximumNidIndexes) {
        var header = new byte[HeaderLength];
        EmailBinary.WriteUInt32(header, 0, 0x4E444221);
        EmailBinary.WriteUInt16(header, 8, 0x4D53);
        EmailBinary.WriteUInt16(header, 10, 23);
        EmailBinary.WriteUInt16(header, 12, 19);
        header[14] = 1;
        header[15] = 1;
        EmailBinary.WriteUInt64(header, 32, _nextPageBid);
        EmailBinary.WriteUInt32(header, 40, 1);
        WriteNidCounters(header, maximumNidIndexes);
        EmailBinary.WriteUInt64(header, 184, checked((ulong)fileLength));
        long lastAmap = FirstAmapOffset + ((Math.Max(fileLength - 1, FirstAmapOffset) - FirstAmapOffset) / AmapInterval) * AmapInterval;
        EmailBinary.WriteUInt64(header, 192, checked((ulong)lastAmap));
        EmailBinary.WriteUInt64(header, 200, checked((ulong)freeBytes));
        EmailBinary.WriteUInt64(header, 216, nbt.Bid);
        EmailBinary.WriteUInt64(header, 224, checked((ulong)nbt.Offset));
        EmailBinary.WriteUInt64(header, 232, bbt.Bid);
        EmailBinary.WriteUInt64(header, 240, checked((ulong)bbt.Offset));
        header[248] = 0x02;
        for (int index = 256; index < 512; index++) header[index] = 0xFF;
        header[512] = 0x80;
        header[513] = 0x00;
        EmailBinary.WriteUInt64(header, 516, _nextBlockBid);
        EmailBinary.WriteUInt32(header, 524, PstCrc32.Compute(header, 8, 516));
        EmailBinary.WriteUInt32(header, 4, PstCrc32.Compute(header, 8, 471));
        WriteAt(0, header);
    }

    private void WriteNidCounters(byte[] header, IReadOnlyList<uint> maximumNidIndexes) {
        if (maximumNidIndexes.Count != 32) {
            throw new InvalidDataException("The PST NID counter table must contain 32 entries.");
        }
        for (int index = 0; index < maximumNidIndexes.Count; index++) {
            EmailBinary.WriteUInt32(header, 44 + index * 4,
                Math.Max(maximumNidIndexes[index], _maximumSubnodeNidIndexes[index]));
        }
    }

    private static void WritePageTrailer(byte[] page, byte pageType, long offset, ulong bid, ushort signature) {
        page[496] = pageType;
        page[497] = pageType;
        EmailBinary.WriteUInt16(page, 498, signature);
        EmailBinary.WriteUInt32(page, 500, PstCrc32.Compute(page, 0, PageDataLength));
        EmailBinary.WriteUInt64(page, 504, bid);
    }

    private void WriteAt(long offset, byte[] bytes) => _output.Write(offset, bytes, bytes.Length);
}
