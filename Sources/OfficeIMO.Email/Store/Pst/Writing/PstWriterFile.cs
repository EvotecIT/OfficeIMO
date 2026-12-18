using static OfficeIMO.Email.Store.PstAllocationMapLayout;

namespace OfficeIMO.Email.Store;

internal sealed class PstWriterFile : IDisposable {
    private const int HeaderLength = 564;
    private const int PageSize = 512;
    private const int PageDataLength = 496;
    private const int BlockTrailerLength = 16;
    private const int MaximumBlockPayload = 8176;
    private const long FirstDataOffset = FirstPmapOffset + PageSize;

    private readonly FileStream _stream;
    private readonly PstWriterBlockJournal _blocks;
    private readonly PstWriterAllocationMap _allocationMap;
    private readonly string _indexPrefix;
    private readonly uint[] _maximumSubnodeNidIndexes = new uint[32];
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
        _stream = new FileStream(path, resume ? FileMode.Open : FileMode.CreateNew,
            FileAccess.ReadWrite, FileShare.Read,
            128 * 1024, FileOptions.SequentialScan);
        _blocks = new PstWriterBlockJournal(string.Concat(_indexPrefix, ".blocks"),
            resume, checkpoint?.BlockCount ?? 0);
        string allocationMapPath = string.Concat(_indexPrefix, ".amap");
        if (resume) TryDelete(allocationMapPath);
        _allocationMap = new PstWriterAllocationMap(allocationMapPath);
        if (checkpoint.HasValue) {
            PstWriterFileCheckpoint state = checkpoint.Value;
            if (_stream.Length < state.StreamLength || state.NextOffset < FirstDataOffset) {
                throw new InvalidDataException("The checkpointed PST working file is truncated.");
            }
            _stream.SetLength(state.StreamLength);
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
            _stream.SetLength(FirstDataOffset);
            RegisterMapPagesThrough(FirstDataOffset);
        }
    }

    internal ulong NextBlockBid => _nextBlockBid;

    internal ulong NextPageBid => _nextPageBid;

    internal long Length => _stream.Length;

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
        return new PstWriterRollbackPoint(_stream.Length, _nextOffset, _nextAmapOffset, _nextPmapOffset,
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
        _stream.SetLength(point.StreamLength);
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

    internal PstWriterFileCheckpoint CaptureCheckpoint() {
        _blocks.Flush(durable: true);
        _stream.Flush(flushToDisk: true);
        return new PstWriterFileCheckpoint(_stream.Length, _nextOffset,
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
        if (bytes.Length <= MaximumBlockPayload) return WriteBlock(bytes, isInternal: false).Bid;
        using (var input = new MemoryStream(bytes, writable: false)) return WriteDataTree(input, bytes.LongLength);
    }

    internal ulong WriteDataTree(Stream input, long length) {
        ArgumentNullException.ThrowIfNull(input);
        if (!input.CanRead) throw new ArgumentException("The PST data source must be readable.", nameof(input));
        if (length < 0 || length > uint.MaxValue) {
            throw new NotSupportedException("One PST data tree cannot exceed 4 GiB.");
        }
        PstWriterDataTreeJournal leaves = NewDataTreeJournal();
        try {
        long remaining = length;
        if (remaining == 0) return WriteBlock(Array.Empty<byte>(), isInternal: false).Bid;
        var buffer = new byte[MaximumBlockPayload];
        while (remaining > 0) {
            int required = checked((int)Math.Min(buffer.Length, remaining));
            int total = 0;
            while (total < required) {
                int read = input.Read(buffer, total, required - total);
                if (read == 0) throw new EndOfStreamException("The PST data source ended before its declared length.");
                total += read;
            }
            var payload = new byte[total];
            Buffer.BlockCopy(buffer, 0, payload, 0, total);
            leaves.Add(WriteBlock(payload, isInternal: false).Bid, checked((uint)payload.Length));
            remaining -= total;
        }
        return WriteDataTreeIndex(leaves);
        } finally {
            leaves.Dispose();
        }
    }

    internal ulong WriteDataTree(Stream input, out long length) {
        ArgumentNullException.ThrowIfNull(input);
        if (!input.CanRead) throw new ArgumentException("The PST data source must be readable.", nameof(input));
        PstWriterDataTreeJournal leaves = NewDataTreeJournal();
        try {
        var buffer = new byte[MaximumBlockPayload];
        long totalLength = 0;
        while (true) {
            int total = 0;
            while (total < buffer.Length) {
                int read = input.Read(buffer, total, buffer.Length - total);
                if (read == 0) break;
                total += read;
            }
            if (total == 0) break;
            totalLength = checked(totalLength + total);
            if (totalLength > uint.MaxValue) {
                throw new NotSupportedException("One PST data tree cannot exceed 4 GiB.");
            }
            var payload = new byte[total];
            Buffer.BlockCopy(buffer, 0, payload, 0, total);
            leaves.Add(WriteBlock(payload, isInternal: false).Bid, checked((uint)total));
            if (total < buffer.Length) break;
        }
        length = totalLength;
        if (leaves.Count == 0) return WriteBlock(Array.Empty<byte>(), isInternal: false).Bid;
        return WriteDataTreeIndex(leaves);
        } finally {
            leaves.Dispose();
        }
    }

    internal ulong WriteDataTreeBlocks(IReadOnlyList<byte[]> blocks) {
        ArgumentNullException.ThrowIfNull(blocks);
        if (blocks.Count == 0) return WriteBlock(Array.Empty<byte>(), isInternal: false).Bid;
        if (blocks.Count == 1) {
            byte[] payload = blocks[0] ??
                throw new ArgumentException("A PST data-tree block cannot be null.", nameof(blocks));
            return WriteBlock(payload, isInternal: false).Bid;
        }
        PstWriterDataTreeJournal leaves = NewDataTreeJournal();
        try {
        ulong total = 0;
        foreach (byte[] payload in blocks) {
            if (payload == null) throw new ArgumentException("A PST data-tree block cannot be null.", nameof(blocks));
            if (payload.Length > MaximumBlockPayload) {
                throw new ArgumentOutOfRangeException(nameof(blocks), "A PST data-tree block exceeds 8176 bytes.");
            }
            total = checked(total + (uint)payload.Length);
            if (total > uint.MaxValue) throw new NotSupportedException("One PST data tree cannot exceed 4 GiB.");
            leaves.Add(WriteBlock(payload, isInternal: false).Bid, checked((uint)payload.Length));
        }
        return WriteDataTreeIndex(leaves);
        } finally {
            leaves.Dispose();
        }
    }

    private ulong WriteDataTreeIndex(PstWriterDataTreeJournal leaves) {
        if (leaves.Count == 1) return leaves.ReadSingle().Bid;

        const int childrenPerBlock = (MaximumBlockPayload - 8) / 8;
        PstWriterDataTreeJournal current = leaves;
        try {
            int level = 1;
            while (current.Count > 1) {
                if (level > 2) throw new NotSupportedException("The PST data tree exceeds the Unicode XBLOCK depth.");
                PstWriterDataTreeJournal parents = NewDataTreeJournal();
                try {
                    var children = new List<PstWriterDataTreeReference>(childrenPerBlock);
                    foreach (PstWriterDataTreeReference child in current.ReadAll()) {
                        children.Add(child);
                        if (children.Count < childrenPerBlock) continue;
                        WriteDataTreeParent(parents, children, level);
                        children.Clear();
                    }
                    if (children.Count > 0) WriteDataTreeParent(parents, children, level);
                } catch {
                    parents.Dispose();
                    throw;
                }
                if (!ReferenceEquals(current, leaves)) current.Dispose();
                current = parents;
                level++;
            }
            return current.ReadSingle().Bid;
        } finally {
            if (!ReferenceEquals(current, leaves)) current.Dispose();
        }
    }

    private void WriteDataTreeParent(PstWriterDataTreeJournal parents,
        IReadOnlyList<PstWriterDataTreeReference> children, int level) {
                int count = children.Count;
                var payload = new byte[8 + count * 8];
                payload[0] = 0x01;
                payload[1] = checked((byte)level);
                PstBinary.WriteUInt16(payload, 2, count);
                uint childLength = 0;
                for (int index = 0; index < count; index++) {
                    childLength = checked(childLength + children[index].Length);
                }
                PstBinary.WriteUInt32(payload, 4, childLength);
                for (int index = 0; index < count; index++) {
                    PstBinary.WriteUInt64(payload, 8 + index * 8, children[index].Bid);
                    AddBlockReference(children[index].Bid);
                }
                parents.Add(WriteBlock(payload, isInternal: true).Bid, childLength);
    }

    internal ulong WriteInternalBlock(byte[] payload) => WriteBlock(payload, isInternal: true).Bid;

    internal void AddBlockReference(ulong bid) {
        if (bid == 0) return;
        _blocks.AddReference(bid);
        // A reference to a block written before the rollback point has to be taken back with the item.
        if (_rollbackBlockCount.HasValue && (long)(((bid & ~3UL) - 0x100) / 4) < _rollbackBlockCount.Value) {
            _rollbackReferences.Add(bid);
        }
    }

    internal long GetContextDataLength(ulong dataBid, ulong subnodeBid) =>
        checked(GetDataTreeLength(dataBid) + GetSubnodeDataLength(subnodeBid));

    private long GetDataTreeLength(ulong bid) {
        if (bid == 0) return 0;
        PstWriterBlock block = _blocks.Get(bid);
        if ((block.Bid & 0x02UL) == 0) return block.Length;
        byte[] payload = ReadBlockPayload(block);
        if (payload.Length < 8 || payload[0] != 0x01 ||
            (payload[1] != 0x01 && payload[1] != 0x02)) {
            throw new InvalidDataException("The PST data-tree root block is invalid.");
        }
        return PstBinary.UInt32(payload, 4);
    }

    private long GetSubnodeDataLength(ulong bid) {
        if (bid == 0) return 0;
        PstWriterBlock block = _blocks.Get(bid);
        byte[] payload = ReadBlockPayload(block);
        if ((block.Bid & 0x02UL) == 0 || payload.Length < 8 || payload[0] != 0x02) {
            throw new InvalidDataException("The PST subnode-tree block is invalid.");
        }
        int count = PstBinary.UInt16(payload, 2);
        if (payload[1] == 0) {
            if (payload.Length < 8 + checked(count * 24)) {
                throw new InvalidDataException("The PST subnode leaf entries are truncated.");
            }
            long length = 0;
            for (int index = 0; index < count; index++) {
                int offset = 8 + index * 24;
                length = checked(length + GetContextDataLength(
                    PstBinary.UInt64(payload, offset + 8),
                    PstBinary.UInt64(payload, offset + 16)));
            }
            return length;
        }
        if (payload[1] == 1) {
            if (payload.Length < 8 + checked(count * 16)) {
                throw new InvalidDataException("The PST subnode index entries are truncated.");
            }
            long length = 0;
            for (int index = 0; index < count; index++) {
                length = checked(length + GetSubnodeDataLength(
                    PstBinary.UInt64(payload, 8 + index * 16 + 8)));
            }
            return length;
        }
        throw new InvalidDataException("The PST subnode-tree level is unsupported.");
    }

    private byte[] ReadBlockPayload(PstWriterBlock block) {
        var payload = new byte[block.Length];
        _stream.Position = block.Offset;
        int total = 0;
        while (total < payload.Length) {
            int read = _stream.Read(payload, total, payload.Length - total);
            if (read == 0) throw new EndOfStreamException("The PST block payload is truncated.");
            total += read;
        }
        return payload;
    }

    private void RebuildInternalBlockState(bool rebuildReferenceCounts, bool rebuildNidIndexes) {
        foreach (PstWriterBlock block in _blocks.ReadAll()) {
            if ((block.Bid & 0x02UL) == 0 || block.Length == 0) continue;
            byte[] payload = ReadBlockPayload(block);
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
        int count = PstBinary.UInt16(payload, 2);
        if (payload.Length < 8 + checked(count * 8)) {
            throw new InvalidDataException("The checkpointed PST XBLOCK entries are truncated.");
        }
        for (int index = 0; index < count; index++) {
            AddBlockReference(PstBinary.UInt64(payload, 8 + index * 8));
        }
    }

    private void RebuildSubnodeState(byte[] payload, bool rebuildReferenceCounts, bool rebuildNidIndexes) {
        if (payload.Length < 8) {
            throw new InvalidDataException("The checkpointed PST subnode block is truncated.");
        }
        int count = PstBinary.UInt16(payload, 2);
        int entrySize = payload[1] == 0 ? 24 : payload[1] == 1 ? 16 : 0;
        if (entrySize == 0 || payload.Length < 8 + checked(count * entrySize)) {
            throw new InvalidDataException("The checkpointed PST subnode entries are invalid.");
        }
        for (int index = 0; index < count; index++) {
            int offset = 8 + index * entrySize;
            if (entrySize == 24 && rebuildNidIndexes) RecordSubnodeNid(PstBinary.UInt32(payload, offset));
            if (!rebuildReferenceCounts) continue;
            if (entrySize == 24) {
                AddBlockReference(PstBinary.UInt64(payload, offset + 8));
                AddBlockReference(PstBinary.UInt64(payload, offset + 16));
            } else {
                AddBlockReference(PstBinary.UInt64(payload, offset + 8));
            }
        }
    }

    internal PstWriterTreeRoot WriteNodeTree(IEnumerable<PstWriterNode> sortedNodes, int count) {
        return WriteBTree(sortedNodes, count, leafEntrySize: 32, pageType: 0x81,
            (page, pageOffset, node) => {
                int offset = pageOffset;
                PstBinary.WriteUInt32(page, offset, node.Nid);
                PstBinary.WriteUInt64(page, offset + 8, node.DataBid);
                PstBinary.WriteUInt64(page, offset + 16, node.SubnodeBid);
                PstBinary.WriteUInt32(page, offset + 24, node.ParentNid);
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
                PstBinary.WriteUInt64(page, pageOffset, block.Bid);
                PstBinary.WriteUInt64(page, pageOffset + 8, checked((ulong)block.Offset));
                PstBinary.WriteUInt16(page, pageOffset + 16, block.Length);
                PstBinary.WriteUInt16(page, pageOffset + 18,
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
        _stream.SetLength(finalLength);
        RegisterMapPagesThrough(finalLength);
        long freeBytes = WriteAllocationMaps(finalLength);
        WriteDensityListPage();
        WriteHeader(finalLength, freeBytes, nbt, bbt, maximumNidIndexes);
        _stream.Flush(flushToDisk: true);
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
        _stream.Dispose();
        _blocks.Dispose();
        _allocationMap.Dispose();
    }

    private PstWriterBlock WriteBlock(byte[] payload, bool isInternal) {
        if (payload.Length > MaximumBlockPayload) {
            throw new ArgumentOutOfRangeException(nameof(payload), "A PST block payload exceeds 8176 bytes.");
        }
        int allocationLength = PstBinary.Align(payload.Length + BlockTrailerLength, 64);
        long offset = Allocate(allocationLength, alignment: 64);
        ulong bid = _nextBlockBid | (isInternal ? 0x02UL : 0UL);
        _nextBlockBid = checked(_nextBlockBid + 4);
        var allocation = new byte[allocationLength];
        Buffer.BlockCopy(payload, 0, allocation, 0, payload.Length);
        int trailerOffset = allocationLength - BlockTrailerLength;
        PstBinary.WriteUInt16(allocation, trailerOffset, payload.Length);
        PstBinary.WriteUInt16(allocation, trailerOffset + 2, PstSignature.Compute(offset, bid));
        PstBinary.WriteUInt32(allocation, trailerOffset + 4, PstCrc32.Compute(payload));
        PstBinary.WriteUInt64(allocation, trailerOffset + 8, bid);
        WriteAt(offset, allocation);
        var block = new PstWriterBlock(bid, offset, payload.Length, referenceCount: 1);
        _blocks.Add(block);
        return block;
    }

    private PstWriterTreeRoot WriteBTree<T>(IEnumerable<T> source, int itemCount,
        int leafEntrySize, byte pageType, Func<byte[], int, T, ulong> writeLeafEntry) {
        int leafCapacity = PageDataLength / leafEntrySize;
        PstWriterPageReferenceJournal current = NewPageReferenceJournal();
        try {
            using (IEnumerator<T> items = source.GetEnumerator()) {
                if (itemCount == 0) {
                    current.Add(WriteBTreeLeafPage(Array.Empty<T>(), leafEntrySize,
                        pageType, writeLeafEntry));
                } else {
                    int remaining = itemCount;
                    while (remaining > 0) {
                        int count = Math.Min(leafCapacity, remaining);
                        var leaf = new List<T>(count);
                        for (int index = 0; index < count; index++) {
                            if (!items.MoveNext()) {
                                throw new InvalidDataException("The PST index source ended before its declared count.");
                            }
                            leaf.Add(items.Current);
                        }
                        current.Add(WriteBTreeLeafPage(leaf, leafEntrySize,
                            pageType, writeLeafEntry));
                        remaining -= count;
                    }
                    if (items.MoveNext()) {
                        throw new InvalidDataException("The PST index source exceeded its declared count.");
                    }
                }
            }

            int pageLevel = 1;
            const int indexEntrySize = 24;
            int indexCapacity = PageDataLength / indexEntrySize;
            while (current.Count > 1) {
                PstWriterPageReferenceJournal next = NewPageReferenceJournal();
                try {
                    var children = new List<PstWriterPageReference>(indexCapacity);
                    foreach (PstWriterPageReference child in current.ReadAll()) {
                        children.Add(child);
                        if (children.Count < indexCapacity) continue;
                        next.Add(WriteBTreeIndexPage(children, pageLevel, pageType));
                        children.Clear();
                    }
                    if (children.Count > 0) {
                        next.Add(WriteBTreeIndexPage(children, pageLevel, pageType));
                    }
                } catch {
                    next.Dispose();
                    throw;
                }
                current.Dispose();
                current = next;
                pageLevel++;
            }
            PstWriterPageReference root = current.ReadSingle();
            return new PstWriterTreeRoot(root.Bid, root.Offset);
        } finally {
            current.Dispose();
        }
    }

    private PstWriterPageReference WriteBTreeLeafPage<T>(IReadOnlyList<T> values,
        int entrySize, byte pageType, Func<byte[], int, T, ulong> writeEntry) {
        var page = new byte[PageSize];
        ulong firstKey = 0;
        for (int index = 0; index < values.Count; index++) {
            int offset = index * entrySize;
            ulong key = writeEntry(page, offset, values[index]);
            if (index == 0) firstKey = key;
        }
        return WriteBTreePage(page, firstKey, values.Count, 0, entrySize, pageType);
    }

    private PstWriterPageReference WriteBTreeIndexPage(
        IReadOnlyList<PstWriterPageReference> children, int level, byte pageType) {
        const int entrySize = 24;
        var page = new byte[PageSize];
        ulong firstKey = 0;
        for (int index = 0; index < children.Count; index++) {
            PstWriterPageReference child = children[index];
            int offset = index * entrySize;
            PstBinary.WriteUInt64(page, offset, child.Key);
            PstBinary.WriteUInt64(page, offset + 8, child.Bid);
            PstBinary.WriteUInt64(page, offset + 16, checked((ulong)child.Offset));
            if (index == 0) firstKey = child.Key;
        }
        return WriteBTreePage(page, firstKey, children.Count, level, entrySize, pageType);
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

    private PstWriterPageReferenceJournal NewPageReferenceJournal() =>
        new PstWriterPageReferenceJournal(string.Concat(_indexPrefix, ".btree.",
            Guid.NewGuid().ToString("N")));

    private PstWriterDataTreeJournal NewDataTreeJournal() =>
        new PstWriterDataTreeJournal(string.Concat(_indexPrefix, ".datatree.",
            Guid.NewGuid().ToString("N")));

    private long Allocate(int length, int alignment) {
        long candidate = (_nextOffset + alignment - 1) & ~(alignment - 1L);
        while (true) {
            long? reserved = FindReservedPageOverlap(candidate, length);
            if (!reserved.HasValue) break;
            candidate = (reserved.Value + PageSize + alignment - 1) & ~(alignment - 1L);
        }
        _nextOffset = checked(candidate + length);
        if (_stream.Length < _nextOffset) _stream.SetLength(_nextOffset);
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
            var page = new byte[PageSize];
            byte[] payload = _allocationMap.Read(amapIndex);
            Buffer.BlockCopy(payload, 0, page, 0, payload.Length);
            int allocated = CountBits(page, PageDataLength);
            freeBytes = checked(freeBytes + (PageDataLength * 8L - allocated) * 64L);
            WritePageTrailer(page, 0x84, amap, checked((ulong)amap), 0);
            WriteAt(amap, page);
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
        PstBinary.WriteUInt32(header, 0, 0x4E444221);
        PstBinary.WriteUInt16(header, 8, 0x4D53);
        PstBinary.WriteUInt16(header, 10, 23);
        PstBinary.WriteUInt16(header, 12, 19);
        header[14] = 1;
        header[15] = 1;
        PstBinary.WriteUInt64(header, 32, _nextPageBid);
        PstBinary.WriteUInt32(header, 40, 1);
        WriteNidCounters(header, maximumNidIndexes);
        PstBinary.WriteUInt64(header, 184, checked((ulong)fileLength));
        long lastAmap = FirstAmapOffset + ((Math.Max(fileLength - 1, FirstAmapOffset) - FirstAmapOffset) / AmapInterval) * AmapInterval;
        PstBinary.WriteUInt64(header, 192, checked((ulong)lastAmap));
        PstBinary.WriteUInt64(header, 200, checked((ulong)freeBytes));
        PstBinary.WriteUInt64(header, 216, nbt.Bid);
        PstBinary.WriteUInt64(header, 224, checked((ulong)nbt.Offset));
        PstBinary.WriteUInt64(header, 232, bbt.Bid);
        PstBinary.WriteUInt64(header, 240, checked((ulong)bbt.Offset));
        header[248] = 0x02;
        for (int index = 256; index < 512; index++) header[index] = 0xFF;
        header[512] = 0x80;
        header[513] = 0x00;
        PstBinary.WriteUInt64(header, 516, _nextBlockBid);
        PstBinary.WriteUInt32(header, 524, PstCrc32.Compute(header, 8, 516));
        PstBinary.WriteUInt32(header, 4, PstCrc32.Compute(header, 8, 471));
        WriteAt(0, header);
    }

    private void WriteNidCounters(byte[] header, IReadOnlyList<uint> maximumNidIndexes) {
        if (maximumNidIndexes.Count != 32) {
            throw new InvalidDataException("The PST NID counter table must contain 32 entries.");
        }
        for (int index = 0; index < maximumNidIndexes.Count; index++) {
            PstBinary.WriteUInt32(header, 44 + index * 4,
                Math.Max(maximumNidIndexes[index], _maximumSubnodeNidIndexes[index]));
        }
    }

    private static void WritePageTrailer(byte[] page, byte pageType, long offset, ulong bid, ushort signature) {
        page[496] = pageType;
        page[497] = pageType;
        PstBinary.WriteUInt16(page, 498, signature);
        PstBinary.WriteUInt32(page, 500, PstCrc32.Compute(page, 0, PageDataLength));
        PstBinary.WriteUInt64(page, 504, bid);
    }

    private void WriteAt(long offset, byte[] bytes) {
        _stream.Position = offset;
        _stream.Write(bytes, 0, bytes.Length);
    }

    private static void TryDelete(string path) {
        try { if (File.Exists(path)) File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

}
