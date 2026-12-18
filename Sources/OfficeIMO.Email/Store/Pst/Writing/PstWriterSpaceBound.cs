using OfficeIMO.Email;
using static OfficeIMO.Email.Store.PstAllocationMapLayout;

namespace OfficeIMO.Email.Store;

/// <summary>Bytes and data blocks a part of the PST occupies, or at most occupies.</summary>
internal readonly struct PstWriterSpace {
    internal PstWriterSpace(long bytes, long blocks) {
        Bytes = bytes;
        Blocks = blocks;
    }

    internal long Bytes { get; }
    internal long Blocks { get; }

    public static PstWriterSpace operator +(PstWriterSpace left, PstWriterSpace right) =>
        new PstWriterSpace(checked(left.Bytes + right.Bytes), checked(left.Blocks + right.Blocks));

    public static PstWriterSpace operator -(PstWriterSpace left, PstWriterSpace right) =>
        new PstWriterSpace(checked(left.Bytes - right.Bytes), checked(left.Blocks - right.Blocks));
}

/// <summary>What one table row or property set adds to a heap-on-node context.</summary>
internal readonly struct PstWriterValueSpace {
    internal PstWriterValueSpace(long heapBytes, long heapAllocations, long subnodes, PstWriterSpace external) {
        HeapBytes = heapBytes;
        HeapAllocations = heapAllocations;
        Subnodes = subnodes;
        External = external;
    }

    /// <summary>Bytes of the values small enough to live in the heap.</summary>
    internal long HeapBytes { get; }
    internal long HeapAllocations { get; }
    /// <summary>Values too large for the heap, each stored in its own subnode data tree.</summary>
    internal long Subnodes { get; }
    internal PstWriterSpace External { get; }

    public static PstWriterValueSpace operator +(PstWriterValueSpace left, PstWriterValueSpace right) =>
        new PstWriterValueSpace(checked(left.HeapBytes + right.HeapBytes),
            checked(left.HeapAllocations + right.HeapAllocations),
            checked(left.Subnodes + right.Subnodes), left.External + right.External);

    public static PstWriterValueSpace operator -(PstWriterValueSpace left, PstWriterValueSpace right) =>
        new PstWriterValueSpace(checked(left.HeapBytes - right.HeapBytes),
            checked(left.HeapAllocations - right.HeapAllocations),
            checked(left.Subnodes - right.Subnodes), left.External - right.External);
}

/// <summary>Rows a folder table will hold once the PST is completed.</summary>
internal sealed class PstWriterTableSpace {
    internal long Rows { get; private set; }
    internal PstWriterValueSpace Values { get; private set; }

    internal void Add(PstWriterValueSpace row) {
        Rows = checked(Rows + 1);
        Values += row;
    }

    internal void Remove(PstWriterValueSpace row) {
        Rows = checked(Rows - 1);
        Values -= row;
    }

    internal void Clear() {
        Rows = 0;
        Values = default;
    }
}

/// <summary>
/// Upper bounds for the structures the PST writer adds when it completes a file. Every bound is at least what the
/// writer produces for the same input, so a projection built from them never falls short of the final file size.
/// </summary>
internal static class PstWriterSpaceBound {
    private const int BlockPayload = 8176;
    private const int FullBlockBytes = 8192;
    private const int DataTreeFanOut = (BlockPayload - 8) / 8;
    private const int SubnodeLeafCapacity = (BlockPayload - 8) / 24;
    private const int BthRecordsPerAllocation = PstWriterHeap.MaximumAllocationBytes / 8;
    private const int PageBytes = 512;
    // A page is aligned to 512 bytes after 64-byte aligned blocks, so it can leave up to 448 bytes unused.
    private const int PageBytesWithAlignment = 1024;
    private const int NodeLeafCapacity = 496 / 32;
    private const int BlockLeafCapacity = 496 / 24;
    private const int BTreeIndexCapacity = 496 / 24;

    /// <summary>Space of one data tree carrying <paramref name="payload"/> bytes.</summary>
    internal static PstWriterSpace DataTree(long payload) {
        long blocks = Math.Max(1, CeilingDivide(payload, BlockPayload));
        if (blocks == 1) return new PstWriterSpace(PstBinary.Align(checked((int)payload) + 16, 64), 1);
        long parents = CeilingDivide(blocks, DataTreeFanOut);
        if (parents > 1) parents++;
        return new PstWriterSpace(checked((blocks + parents) * FullBlockBytes), blocks + parents);
    }

    /// <summary>What one variable-length property value adds to a heap-on-node context.</summary>
    internal static PstWriterValueSpace Value(long length) {
        if (length <= 0) return default;
        if (length <= PstWriterHeap.MaximumAllocationBytes) return new PstWriterValueSpace(length, 1, 0, default);
        return new PstWriterValueSpace(0, 0, 1, DataTree(length));
    }

    /// <summary>What a string property value adds, stored as UTF-16 with its terminator.</summary>
    internal static PstWriterValueSpace Text(string? value) =>
        string.IsNullOrWhiteSpace(value) ? default : Value(checked(((long)value!.Length + 1) * 2));

    /// <summary>What one table row adds to its table's heap and subnodes.</summary>
    internal static PstWriterValueSpace TableRow(IEnumerable<MapiProperty> properties) {
        PstWriterValueSpace space = default;
        foreach (MapiProperty property in properties) {
            if (property == null || PstTableContextWriter.IsStoredInRow(property.PropertyType)) continue;
            long length;
            try {
                length = PstPropertyValueWriter.EncodeVariable(property, 65001).LongLength;
            } catch (Exception exception) when (exception is ArgumentException ||
                exception is InvalidCastException || exception is FormatException ||
                exception is OverflowException || exception is NotSupportedException ||
                exception is InvalidDataException) {
                // The table writer omits a cell it cannot encode.
                continue;
            }
            space += Value(length);
        }
        return space;
    }

    /// <summary>Space of a property context holding <paramref name="properties"/> entries.</summary>
    internal static PstWriterSpace PropertyContext(int properties, PstWriterValueSpace values) {
        long records = checked((long)properties * 8);
        long recordAllocations = Math.Max(1, CeilingDivide(properties, BthRecordsPerAllocation));
        if (recordAllocations > 1) {
            records = checked(records + recordAllocations * 8 * 2);
            recordAllocations = checked(recordAllocations * 2);
        }
        long heap = Heap(checked(8 + records + values.HeapBytes),
            checked(1 + recordAllocations + values.HeapAllocations));
        return DataTree(heap) + values.External + SubnodeTree(values.Subnodes);
    }

    /// <summary>Space of a table context with the given columns, row width and rows.</summary>
    internal static PstWriterSpace Table(int columns, int rowSize, long rows, PstWriterValueSpace values) {
        long bthBytes = 0;
        long bthAllocations = 0;
        if (rows > 0) {
            long leaves = CeilingDivide(rows, BthRecordsPerAllocation);
            bthBytes = checked(rows * 8 + leaves * 16 + 8);
            bthAllocations = checked(leaves * 2 + 2);
        }
        long heap = Heap(checked(22 + columns * 8L + 8 + bthBytes + values.HeapBytes),
            checked(2 + bthAllocations + values.HeapAllocations));
        PstWriterSpace space = DataTree(heap) + values.External;
        long subnodes = values.Subnodes;
        if (rows > 0) {
            long rowsPerBlock = BlockPayload / rowSize;
            long blocks = CeilingDivide(rows, rowsPerBlock);
            space += DataTree(blocks == 1 ? checked(rows * rowSize) : checked(blocks * BlockPayload));
            subnodes++;
        }
        return space + SubnodeTree(subnodes);
    }

    /// <summary>Space of a heap holding sorted fixed-size records, such as the hierarchy map.</summary>
    internal static PstWriterSpace RecordHeap(long records, int recordSize, long fixedBytes, long fixedAllocations) {
        long perAllocation = Math.Max(1, PstWriterHeap.MaximumAllocationBytes / recordSize);
        long leaves = Math.Max(1, CeilingDivide(records, perAllocation));
        long bytes = checked(records * recordSize + leaves * (recordSize + 8L) * 2 + fixedBytes);
        return DataTree(Heap(bytes, checked(leaves * 2 + 2 + fixedAllocations)));
    }

    /// <summary>Bytes of the node or block B-tree pages for <paramref name="entries"/> entries.</summary>
    internal static long NodeTree(long entries) => BTree(entries, NodeLeafCapacity);

    /// <inheritdoc cref="NodeTree"/>
    internal static long BlockTree(long entries) => BTree(entries, BlockLeafCapacity);

    /// <summary>
    /// Bound for a run of <paramref name="bytes"/> appended to the file: allocations step over the allocation map pages
    /// reserved inside it, which can leave up to one block of unused space before each page.
    /// </summary>
    internal static long WithReservedPages(long bytes) {
        // One AMap every 253,952 bytes, one PMap every eighth, and rarer FMap and FPMap pages: fewer than one
        // reserved page per 225,000 bytes, plus the ones at either end. Each costs at most a block and the page.
        const long PerPage = FullBlockBytes + PageBytes;
        long pages = bytes / 225_000 + 4;
        long total = checked(bytes + pages * PerPage);
        pages = total / 225_000 + 4;
        return checked(bytes + pages * PerPage);
    }

    /// <summary>The length <see cref="PstWriterFile.FinalizeFile(PstWriterTreeRoot, PstWriterTreeRoot, IReadOnlyList{uint})"/> gives a file whose data ends at <paramref name="dataEnd"/>.</summary>
    internal static long FinalLength(long dataEnd) {
        long position = Math.Max(dataEnd, FirstAmapOffset + 2 * PageBytes);
        long coverageIndex = (position - 1 - FirstAmapOffset) / AmapInterval;
        return checked(FirstAmapOffset + (coverageIndex + 1) * AmapInterval);
    }

    private static long Heap(long allocationBytes, long allocations) {
        // A single heap block holds its 12-byte header, the allocations and a two-byte map entry for each.
        long single = checked(allocationBytes + allocations * 2 + 24);
        if (single <= BlockPayload && allocations <= 2040) return single;
        // A block that fills up is at least 55 percent used: it closes only when the next allocation, at most
        // 3,580 bytes, no longer fits, or when it holds 2,043 allocations of at least one byte each.
        return checked(single * 2 + BlockPayload);
    }

    private static PstWriterSpace SubnodeTree(long entries) {
        if (entries <= 0) return default;
        long leaves = CeilingDivide(entries, SubnodeLeafCapacity);
        if (leaves == 1) return new PstWriterSpace(PstBinary.Align(checked((int)(8 + entries * 24 + 16)), 64), 1);
        return new PstWriterSpace(checked((leaves + 1) * FullBlockBytes), leaves + 1);
    }

    private static long BTree(long entries, int leafCapacity) {
        long level = Math.Max(1, CeilingDivide(entries, leafCapacity));
        long pages = level;
        while (level > 1) {
            level = CeilingDivide(level, BTreeIndexCapacity);
            pages += level;
        }
        return checked(pages * PageBytesWithAlignment);
    }

    private static long CeilingDivide(long value, long divisor) =>
        value <= 0 ? 0 : (value + divisor - 1) / divisor;
}
