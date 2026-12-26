namespace OfficeIMO.Email.Store;

internal sealed class PstHeap {
    private readonly PstDataTree? _dataTree;
    private readonly ArraySegment<byte> _onlyBlock;
    private readonly IReadOnlyDictionary<uint, PstSubnodeReference> _subnodes;
    private readonly PstNdbReader _ndb;
    private readonly EmailStoreReaderOptions _options;
    private readonly CancellationToken _cancellationToken;
    private readonly byte _clientSignature;
    private readonly uint _userRoot;

    internal PstHeap(PstDataTree dataTree, IReadOnlyDictionary<uint, PstSubnodeReference> subnodes,
        PstNdbReader ndb, EmailStoreReaderOptions options, CancellationToken cancellationToken)
        : this(dataTree, new ArraySegment<byte>(dataTree.GetBlock(0)), subnodes, ndb, options, cancellationToken) { }

    /// <summary>Reads a heap of one block that <see cref="ReturnBlock"/> gives back to the NDB reader.</summary>
    internal PstHeap(ArraySegment<byte> onlyBlock, IReadOnlyDictionary<uint, PstSubnodeReference> subnodes,
        PstNdbReader ndb, EmailStoreReaderOptions options, CancellationToken cancellationToken)
        : this(null, onlyBlock, subnodes, ndb, options, cancellationToken) { }

    private PstHeap(PstDataTree? dataTree, ArraySegment<byte> first, IReadOnlyDictionary<uint, PstSubnodeReference> subnodes,
        PstNdbReader ndb, EmailStoreReaderOptions options, CancellationToken cancellationToken) {
        _dataTree = dataTree;
        if (dataTree == null) _onlyBlock = first;
        _subnodes = subnodes;
        _ndb = ndb;
        _options = options;
        _cancellationToken = cancellationToken;
        if (first.Count < 12 || first.Array![first.Offset + 2] != 0xEC) {
            throw new InvalidDataException("The PST node does not contain a valid Heap-on-Node header.");
        }
        _clientSignature = first.Array[first.Offset + 3];
        _userRoot = PstBinary.UInt32(first.Array, first.Offset + 4);
    }

    internal byte ClientSignature => _clientSignature;
    internal uint UserRoot => _userRoot;

    /// <summary>Ends the use of a heap that was read into a shared buffer. Its values are copies and stay valid.</summary>
    internal void ReturnBlock() {
        if (_dataTree == null) _ndb.ReturnHeapBlock(_onlyBlock);
    }

    private ArraySegment<byte> GetBlock(int index) {
        if (_dataTree != null) return new ArraySegment<byte>(_dataTree.GetBlock(index));
        if (index != 0) throw new InvalidDataException("A PST data-tree block index is out of range.");
        return _onlyBlock;
    }

    internal byte[] GetAllocation(uint hid) {
        ArraySegment<byte> allocation = LocateAllocation(hid);
        if (allocation.Count == 0) return Array.Empty<byte>();
        var result = new byte[allocation.Count];
        Buffer.BlockCopy(allocation.Array!, allocation.Offset, result, 0, result.Length);
        return result;
    }

    /// <summary>Finds an allocation inside its heap block without copying it.</summary>
    private ArraySegment<byte> LocateAllocation(uint hid) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (hid == 0) return new ArraySegment<byte>(Array.Empty<byte>());
        if ((hid & 0x1F) != 0) {
            throw new InvalidDataException(string.Concat(
                "Heap allocation identifier 0x", hid.ToString("X8", CultureInfo.InvariantCulture),
                " has non-HID type 0x", (hid & 0x1F).ToString("X2", CultureInfo.InvariantCulture), "."));
        }

        int allocationIndexBits = _ndb.HeapAllocationIndexBits;
        uint allocationIndexMask = (1U << allocationIndexBits) - 1U;
        int allocationIndex = checked((int)((hid >> 5) & allocationIndexMask)) - 1;
        int blockIndex = checked((int)(hid >> (5 + allocationIndexBits)));
        if (allocationIndex < 0) {
            throw new InvalidDataException("A heap allocation identifier is out of range.");
        }

        ArraySegment<byte> segment;
        try {
            segment = GetBlock(blockIndex);
        } catch (InvalidDataException exception) {
            throw new InvalidDataException(string.Concat(
                "Heap allocation identifier 0x", hid.ToString("X8", CultureInfo.InvariantCulture),
                " references an unavailable HN data block."), exception);
        }
        // The block starts its array, which can be longer than the block.
        byte[] block = segment.Array!;
        int blockLength = segment.Count;
        EnsureInBlock(blockLength, 0, 2);
        int mapOffset = PstBinary.UInt16(block, 0);
        EnsureInBlock(blockLength, mapOffset, 4);
        int allocationCount = PstBinary.UInt16(block, mapOffset);
        if (allocationIndex >= allocationCount) {
            throw new InvalidDataException(string.Concat(
                "Heap allocation identifier 0x", hid.ToString("X8", CultureInfo.InvariantCulture),
                " requests allocation ", (allocationIndex + 1).ToString(CultureInfo.InvariantCulture),
                " from a page containing ", allocationCount.ToString(CultureInfo.InvariantCulture),
                " allocations (block-bytes=", blockLength.ToString(CultureInfo.InvariantCulture),
                ", map-offset=", mapOffset.ToString(CultureInfo.InvariantCulture),
                ")."));
        }
        int offsetsStart = mapOffset + 4;
        EnsureInBlock(blockLength, offsetsStart, checked((allocationCount + 1) * 2));
        int start = PstBinary.UInt16(block, offsetsStart + allocationIndex * 2);
        int end = PstBinary.UInt16(block, offsetsStart + (allocationIndex + 1) * 2);
        if (start < 0 || end < start || end > mapOffset) {
            throw new InvalidDataException("A heap allocation range is invalid.");
        }
        return new ArraySegment<byte>(block, start, end - start);
    }

    private static void EnsureInBlock(int blockLength, int offset, int count) {
        if (offset > blockLength - count) throw new InvalidDataException("A PST structure is truncated.");
    }

    // limitName is the option that set maximumBytes, named when the value exceeds it.
    internal byte[] ResolveHnid(uint hnid, long maximumBytes,
        string limitName = nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes)) {
        if (hnid == 0) return Array.Empty<byte>();
        if ((hnid & 0x1F) == 0) return GetAllocation(hnid);
        if (!_subnodes.TryGetValue(hnid, out PstSubnodeReference? subnode)) {
            throw new InvalidDataException(string.Concat("The PST node does not contain subnode 0x",
                hnid.ToString("X", CultureInfo.InvariantCulture), "."));
        }
        return _ndb.ReadDataTree(subnode.DataBid, maximumBytes, _cancellationToken, limitName)
            .ToArray(maximumBytes, limitName);
    }

    internal PstDataTree ResolveHnidTree(uint hnid, long maximumBytes) {
        if (hnid == 0) return new PstDataTree(Array.Empty<byte[]>(), 0);
        if ((hnid & 0x1F) == 0) {
            byte[] allocation = GetAllocation(hnid);
            return new PstDataTree(new[] { allocation }, allocation.LongLength);
        }
        if (!_subnodes.TryGetValue(hnid, out PstSubnodeReference? subnode)) {
            throw new InvalidDataException(string.Concat("The PST node does not contain subnode 0x",
                hnid.ToString("X", CultureInfo.InvariantCulture), "."));
        }
        return _ndb.ReadDataTree(subnode.DataBid, maximumBytes, _cancellationToken);
    }

    internal long GetHnidLength(uint hnid, long maximumBytes) {
        if (hnid == 0) return 0;
        long length;
        if ((hnid & 0x1F) == 0) {
            length = LocateAllocation(hnid).Count;
        } else {
            if (!_subnodes.TryGetValue(hnid, out PstSubnodeReference? subnode)) {
                throw new InvalidDataException(string.Concat("The PST node does not contain subnode 0x",
                    hnid.ToString("X", CultureInfo.InvariantCulture), "."));
            }
            length = _ndb.GetDataTreeLength(subnode.DataBid);
        }
        if (length > maximumBytes) {
            throw EmailStoreLimit.Exceeded(
                nameof(EmailStoreReaderOptions.MaxAttachmentBytes), length, maximumBytes);
        }
        return length;
    }

    /// <summary>Streams HNID payload blocks so large table row matrices are not retained as one tree.</summary>
    internal IEnumerable<byte[]> EnumerateHnidBlocks(uint hnid, long maximumBytes, string limitName) {
        if (hnid == 0) yield break;
        if ((hnid & 0x1F) == 0) {
            yield return GetAllocation(hnid);
            yield break;
        }
        if (!_subnodes.TryGetValue(hnid, out PstSubnodeReference? subnode)) {
            throw new InvalidDataException(string.Concat("The PST node does not contain subnode 0x",
                hnid.ToString("X", CultureInfo.InvariantCulture), "."));
        }
        foreach (byte[] block in _ndb.EnumerateDataBlocks(
            subnode.DataBid, maximumBytes, _cancellationToken, limitName)) {
            yield return block;
        }
    }

    /// <summary>Returns how many records a tree without index levels holds, or 0 when only reading it can tell.</summary>
    internal int CountBthLeafRecords(uint rootHid, int recordSize, int indexLevels) =>
        indexLevels == 0 ? LocateAllocation(rootHid).Count / recordSize : 0;

    /// <summary>Streams leaf records as segments of their heap block. The caller must not change them.</summary>
    internal IEnumerable<ArraySegment<byte>> EnumerateBthLeafRecords(uint rootHid, int keySize, int valueSize,
        int indexLevels) => EnumerateBthLeafRecordsCore(rootHid, keySize, valueSize, indexLevels, 0,
            // Every allocation of a tree has one parent. A repeated one is a cycle, or shared children that double with each level.
            indexLevels > 0 ? new HashSet<uint>() : null, parentHid: 0, parentRecordIndex: -1);

    private IEnumerable<ArraySegment<byte>> EnumerateBthLeafRecordsCore(uint hid, int keySize, int valueSize,
        int remainingIndexLevels, int depth, HashSet<uint>? visited,
        uint parentHid, int parentRecordIndex) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (depth > _options.MaxBTreeDepth) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxBTreeDepth),
                depth, _options.MaxBTreeDepth);
        }
        if (visited != null && hid != 0 && !visited.Add(hid)) throw new InvalidDataException("The PST BTree-on-Heap uses an allocation more than once.");
        ArraySegment<byte> allocation;
        try {
            allocation = LocateAllocation(hid);
        } catch (InvalidDataException exception) when (parentRecordIndex >= 0) {
            throw new InvalidDataException(string.Concat(
                "BTree-on-Heap allocation 0x", parentHid.ToString("X8", CultureInfo.InvariantCulture),
                " record ", parentRecordIndex.ToString(CultureInfo.InvariantCulture),
                " references invalid child 0x", hid.ToString("X8", CultureInfo.InvariantCulture),
                ": ", exception.Message), exception);
        }
        int recordSize = keySize + (remainingIndexLevels > 0 ? 4 : valueSize);
        if (recordSize <= 0 || allocation.Count % recordSize != 0) {
            throw new InvalidDataException(string.Concat(
                "BTree-on-Heap allocation 0x", hid.ToString("X8", CultureInfo.InvariantCulture),
                " has ", allocation.Count.ToString(CultureInfo.InvariantCulture),
                " bytes, which is not divisible by its ",
                recordSize.ToString(CultureInfo.InvariantCulture), "-byte record size at index level ",
                remainingIndexLevels.ToString(CultureInfo.InvariantCulture), "."));
        }
        int count = allocation.Count / recordSize;
        for (int index = 0; index < count; index++) {
            int offset = allocation.Offset + index * recordSize;
            if (remainingIndexLevels > 0) {
                uint child = PstBinary.UInt32(allocation.Array!, offset + keySize);
                foreach (ArraySegment<byte> record in EnumerateBthLeafRecordsCore(child, keySize, valueSize,
                    remainingIndexLevels - 1, depth + 1, visited, hid, index)) yield return record;
            } else {
                yield return new ArraySegment<byte>(allocation.Array!, offset, recordSize);
            }
        }
    }
}
