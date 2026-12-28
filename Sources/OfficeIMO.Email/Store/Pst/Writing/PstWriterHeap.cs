namespace OfficeIMO.Email.Store;

internal sealed partial class PstWriterHeap : IDisposable {
    internal const int MaximumAllocationBytes = 3580;
    private const int MaximumBlockPayload = 8176;
    private const int AllocationIndexBits = 11;
    private const int MaximumAllocationsPerBlock = (1 << AllocationIndexBits) - 1;
    private const int FirstBitmapBlock = 8;
    private const int BitmapBlockInterval = 128;
    private readonly byte _clientSignature;
    private readonly List<HeapBlock> _completedBlocks = new List<HeapBlock>();
    private HeapBlock _current = new HeapBlock(0, HeaderSize(0));

    internal PstWriterHeap(byte clientSignature, Func<string>? createSpillPath = null) {
        _clientSignature = clientSignature;
        _createSpillPath = createSpillPath;
    }

    internal uint Add(byte[] value) {
        ArgumentNullException.ThrowIfNull(value);
        if (value.Length > MaximumAllocationBytes) {
            throw new ArgumentOutOfRangeException(nameof(value), "A PST heap allocation exceeds 3580 bytes.");
        }

        if (!_current.CanAdd(value.Length)) {
            int index = _current.Index + 1;
            if (index > ushort.MaxValue) throw new NotSupportedException("The PST heap exceeds 65,536 blocks.");
            CompleteBlock(_current);
            _current = new HeapBlock(index, HeaderSize(index));
        }
        int allocationIndex = _current.Add(value);
        return checked(((uint)_current.Index << (5 + AllocationIndexBits)) |
            ((uint)(allocationIndex + 1) << 5));
    }

    /// <summary>Length of the heap once it is written: every block but the last is padded.</summary>
    internal long SerializedLength => (long)_current.Index * MaximumBlockPayload + _current.UsedLength;

    internal IReadOnlyList<byte[]> Build(uint userRoot) {
        if (_spill != null) throw new InvalidOperationException("Write the spilled PST heap directly to a PST file.");
        var result = new byte[_completedBlocks.Count + 1][];
        int last = _current.Index;
        result[last] = BuildBlock(_current, padToFullBlock: false, userRoot);
        foreach (HeapBlock block in _completedBlocks) {
            result[block.Index] = BuildBlock(block, padToFullBlock: true, userRoot);
        }
        WriteFillLevels(result[0], 8, 0, FirstBitmapBlock, last, result[last].Length);
        for (int index = FirstBitmapBlock; index <= last; index += BitmapBlockInterval) {
            WriteFillLevels(result[index], 2, index, BitmapBlockInterval, last, result[last].Length);
        }
        return result;
    }

    private byte[] BuildBlock(HeapBlock block, bool padToFullBlock, uint userRoot) {
        var allocations = new List<byte[]>(block.Allocations);
        int dataLength = block.DataLength;
        if (padToFullBlock) {
            // Reserve the unused tail of each full block using legal-sized allocations.
            while (allocations.Count < MaximumAllocationsPerBlock) {
                int mapLengthWithFiller = 4 + (allocations.Count + 2) * 2;
                int filler = Math.Min(MaximumAllocationBytes, MaximumBlockPayload - dataLength - mapLengthWithFiller);
                if (filler <= 0) break;
                allocations.Add(new byte[filler]);
                dataLength += filler;
            }
        }
        int mapOffset = (dataLength + 1) & ~1;
        int mapLength = checked(4 + (allocations.Count + 1) * 2);
        int usedLength = checked(mapOffset + mapLength);
        int outputLength = padToFullBlock ? MaximumBlockPayload : usedLength;
        if (usedLength > outputLength || outputLength > MaximumBlockPayload) {
            throw new InvalidOperationException("A PST heap block exceeds its data-block capacity.");
        }
        var bytes = new byte[outputLength];
        EmailBinary.WriteUInt16(bytes, 0, mapOffset);
        if (block.Index == 0) {
            bytes[2] = 0xEC;
            bytes[3] = _clientSignature;
            EmailBinary.WriteUInt32(bytes, 4, userRoot);
        }
        int cursor = block.HeaderSize;
        EmailBinary.WriteUInt16(bytes, mapOffset, allocations.Count);
        EmailBinary.WriteUInt16(bytes, mapOffset + 2, 0);
        EmailBinary.WriteUInt16(bytes, mapOffset + 4, cursor);
        for (int index = 0; index < allocations.Count; index++) {
            byte[] allocation = allocations[index];
            Buffer.BlockCopy(allocation, 0, bytes, cursor, allocation.Length);
            cursor += allocation.Length;
            EmailBinary.WriteUInt16(bytes, mapOffset + 6 + index * 2, cursor);
        }
        return bytes;
    }

    private static void WriteFillLevels(byte[] bytes, int offset, int firstBlock, int capacity,
        int lastBlock, int lastBlockLength) {
        int count = Math.Min(capacity, lastBlock - firstBlock + 1);
        for (int index = 0; index < count; index++) {
            int blockLength = firstBlock + index < lastBlock ? MaximumBlockPayload : lastBlockLength;
            SetNibble(bytes, offset, index, FillLevel(blockLength));
        }
    }

    private static int FillLevel(int blockLength) {
        int free = MaximumBlockPayload - blockLength;
        if (free < 8) return 0xF;
        if (free < 16) return 0xE;
        if (free < 32) return 0xD;
        if (free < 64) return 0xC;
        if (free < 128) return 0xB;
        if (free < 256) return 0xA;
        if (free < 512) return 0x9;
        if (free < 768) return 0x8;
        if (free < 1024) return 0x7;
        if (free < 1280) return 0x6;
        if (free < 1536) return 0x5;
        if (free < 1792) return 0x4;
        if (free < 2048) return 0x3;
        if (free < 2560) return 0x2;
        if (free < 3584) return 0x1;
        return 0x0;
    }

    private static void SetNibble(byte[] bytes, int offset, int index, int value) {
        int byteOffset = offset + index / 2;
        if ((index & 1) == 0) bytes[byteOffset] = checked((byte)((bytes[byteOffset] & 0xF0) | value));
        else bytes[byteOffset] = checked((byte)((bytes[byteOffset] & 0x0F) | (value << 4)));
    }

    private static int HeaderSize(int blockIndex) => blockIndex == 0
        ? 12
        : blockIndex >= FirstBitmapBlock && (blockIndex - FirstBitmapBlock) % BitmapBlockInterval == 0 ? 66 : 2;

    private sealed class HeapBlock {
        internal HeapBlock(int index, int headerSize) {
            Index = index;
            HeaderSize = headerSize;
            DataLength = headerSize;
        }
        internal int Index { get; }
        internal int HeaderSize { get; }
        internal int DataLength { get; private set; }
        internal List<byte[]> Allocations { get; } = new List<byte[]>();
        /// <summary>Length of the block without padding: its data and its page map.</summary>
        internal int UsedLength => ((DataLength + 1) & ~1) + 4 + (Allocations.Count + 1) * 2;

        internal bool CanAdd(int length) {
            // Leave room for padding allocations if the page reaches its allocation
            // count before it fills. Even zero-length values may need two fillers.
            if (Allocations.Count >= MaximumAllocationsPerBlock - 2) return false;
            int mapOffset = (DataLength + length + 1) & ~1;
            int mapLength = 4 + (Allocations.Count + 2) * 2;
            return mapOffset + mapLength <= MaximumBlockPayload;
        }

        internal int Add(byte[] value) {
            int index = Allocations.Count;
            Allocations.Add(value);
            DataLength += value.Length;
            return index;
        }
    }
}
