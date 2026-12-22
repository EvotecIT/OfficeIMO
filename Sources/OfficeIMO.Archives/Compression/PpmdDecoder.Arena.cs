using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace OfficeIMO.Archives.Compression;

internal sealed partial class PpmdDecoder {
    // Positions count six-byte nodes. A unit is two nodes: two symbol entries, or a context record.
    private const int NodeSize = 6, NodesPerUnit = 2, UnitSize = NodeSize * NodesPerUnit;
    private const int ClassCount = 38, LargestBlock = 128;
    private const int LargestClass = ClassCount - 1;
    private const int InitialTextNodes = 1024, InitialUnitNodes = 4096;
    private const byte FreeMark = 0;
    private static readonly byte[] ClassUnits = CreateClassUnits();
    private static readonly byte[] ClassOfUnits = CreateClassOfUnits();

    private readonly int[] _free = new int[ClassCount];
    private readonly int[] _freeCount = new int[ClassCount];
    private Node[] _nodes = Array.Empty<Node>();
    private long _arenaSize;
    private int _fullNodes;
    // Memory grows with the model. Until it reaches the declared size, the text area and the gap are shorter than declared,
    // and GrowArena keeps enough room in both for one symbol, so the difference never shows.
    private bool _partial;
    private int _symbolReserve;
    private int _textEnd;
    private int _textLimit;
    private int _unitsStart;
    private int _gapLow, _gapHigh;
    private int _mergeWait;

    /// <summary>A symbol entry; the header of a context record; the second half of a record with several symbols; or a link
    /// in a list of free blocks. <see cref="Link"/> is a node position when positive and a text offset when negative.</summary>
    [StructLayout(LayoutKind.Explicit, Size = NodeSize, Pack = 2)]
    private struct Node {
        [FieldOffset(0)] internal byte Symbol;
        [FieldOffset(1)] internal byte Count;
        [FieldOffset(0)] internal ushort Total;
        [FieldOffset(2)] internal int Link;
    }

    private static byte[] CreateClassUnits() {
        var units = new byte[ClassCount];
        for (int i = 0, size = 0; i < units.Length; i++) units[i] = (byte)(size += Math.Min(i / 4 + 1, 4));
        return units;
    }

    private static byte[] CreateClassOfUnits() {
        var classes = new byte[LargestBlock + 1];
        for (int units = 1, index = 0; units < classes.Length; units++) {
            if (units > ClassUnits[index]) index++;
            classes[units] = (byte)index;
        }
        return classes;
    }

    private void AllocateArena(uint size) {
        _arenaSize = size;
        _fullNodes = (int)(((long)size + UnitSize - 1) / UnitSize) * NodesPerUnit;
        // One symbol adds at most a record per order and moves one block per order.
        _symbolReserve = (_order + 2) * (LargestBlock + 1) * NodesPerUnit;
        int initial = InitialTextNodes + InitialUnitNodes + _symbolReserve;
        _partial = initial < _fullNodes / 2;
        int nodes = _partial ? initial : _fullNodes;
        _budget.Charge(0, (long)nodes * NodeSize + _single.Length * sizeof(ushort));
        _nodes = new Node[nodes];
    }

    private void ResetArena() {
        Array.Clear(_free, 0, _free.Length);
        Array.Clear(_freeCount, 0, _freeCount.Length);
        _mergeWait = 0;
        _textEnd = 0;
        int units = (int)(_arenaSize / 8 / UnitSize) * 7;
        _textLimit = (int)(_arenaSize - (long)units * UnitSize);
        _unitsStart = _partial ? InitialTextNodes : _nodes.Length - units * NodesPerUnit;
        _gapLow = _unitsStart;
        _gapHigh = _nodes.Length;
    }

    /// <summary>Moves the model into a larger array while it is still smaller than the declared arena. Runs between symbols,
    /// when only the current context refers to a position.</summary>
    private void GrowArena() {
        int textNodes = _unitsStart, unitNodes = _nodes.Length - _unitsStart;
        if (_textEnd / NodeSize + 2 >= textNodes) textNodes *= 2;
        if (_gapHigh - _gapLow < _symbolReserve) unitNodes *= 2;
        long wanted = (long)textNodes + unitNodes;
        int length = wanted < _fullNodes / 2 ? (int)wanted : _fullNodes;
        if (length == _fullNodes) {
            _partial = false;
            textNodes = length - (int)(_arenaSize / 8 / UnitSize) * 7 * NodesPerUnit;
        }
        _token.ThrowIfCancellationRequested();
        _budget.Charge(0, (long)length * NodeSize);

        Node[] old = _nodes, nodes = new Node[length];
        Array.Copy(old, 0, nodes, 0, Math.Min(_unitsStart, _textEnd / NodeSize + 1));
        Array.Copy(old, _unitsStart, nodes, textNodes, _gapLow - _unitsStart);
        Array.Copy(old, _gapHigh, nodes, length - (old.Length - _gapHigh), old.Length - _gapHigh);
        int blocks = textNodes - _unitsStart, records = length - old.Length;
        // Every unit above the gap is still a live context record.
        for (int context = _gapHigh + records; context < length; context += NodesPerUnit) {
            if (nodes[context].Link != 0) nodes[context].Link += records;
            int first = context + 1, count = 1;
            if (nodes[context].Symbol != 0) {
                first = nodes[context + 1].Link += blocks;
                count = nodes[context].Symbol + 1;
            }
            for (int i = first; i < first + count; i++) if (nodes[i].Link > 0) nodes[i].Link += records;
        }
        for (int i = 0; i < _free.Length; i++) {
            if (_free[i] == 0) continue;
            for (int block = _free[i] += blocks; nodes[block].Link != 0; block = nodes[block].Link) nodes[block].Link += blocks;
        }
        _top += records;
        _unitsStart += blocks;
        _gapLow += blocks;
        _gapHigh += records;
        _nodes = nodes;
    }

    private byte ReadText(int offset) => MemoryMarshal.AsBytes(_nodes.AsSpan(offset / NodeSize, 1))[offset % NodeSize];

    /// <summary>Remembers a symbol. Returns false when the text area has met the blocks.</summary>
    private bool StoreText(byte symbol) {
        MemoryMarshal.AsBytes(_nodes.AsSpan(_textEnd / NodeSize, 1))[_textEnd % NodeSize] = symbol;
        return ++_textEnd < _textLimit;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int UnitsFor(int symbols) => (symbols + 1) >> 1;

    private void Push(int block, int index) {
        ref Node node = ref _nodes[block];
        node.Symbol = (byte)index;
        node.Count = FreeMark;
        node.Link = _free[index];
        _free[index] = block;
        _freeCount[index]++;
    }

    private int Pop(int index) {
        int block = _free[index];
        _free[index] = _nodes[block].Link;
        _freeCount[index]--;
        return block;
    }

    /// <summary>Puts 1 to 128 spare units on the lists, as one or two blocks of listed sizes.</summary>
    private void Shelve(int block, int units) {
        int index = ClassOfUnits[units];
        if (ClassUnits[index] != units) {
            int front = ClassUnits[--index];
            Push(block + front * NodesPerUnit, ClassOfUnits[units - front]);
        }
        Push(block, index);
    }

    /// <summary>Returns a block of the size class, or 0 when memory has run out.</summary>
    private int AllocateBlock(int index) {
        if (_free[index] != 0) return Pop(index);
        int nodes = ClassUnits[index] * NodesPerUnit;
        if (_gapHigh - _gapLow < nodes) return AllocateSlow(index);
        int block = _gapLow;
        _gapLow += nodes;
        return block;
    }

    private int AllocateContext() {
        if (_gapHigh != _gapLow) return _gapHigh -= NodesPerUnit;
        return _free[0] != 0 ? Pop(0) : AllocateSlow(0);
    }

    private int AllocateSlow(int index) {
        if (_mergeWait == 0) {
            MergeFreeBlocks();
            if (_free[index] != 0) return Pop(index);
        }
        int units = ClassUnits[index];
        for (int larger = index + 1; larger < ClassCount; larger++) {
            if (_free[larger] == 0) continue;
            int block = Pop(larger);
            Shelve(block + units * NodesPerUnit, ClassUnits[larger] - units);
            return block;
        }
        _mergeWait--;
        if (_textLimit - _textEnd <= units * UnitSize) return 0;
        MoveUnitsStart(-units);
        return _unitsStart;
    }

    private void MoveUnitsStart(int units) {
        _unitsStart += units * NodesPerUnit;
        _textLimit += units * UnitSize;
    }

    /// <summary>Joins neighbouring free blocks and lists them again. The order of the walk decides the order of the new lists.</summary>
    private void MergeFreeBlocks() {
        _token.ThrowIfCancellationRequested();
        _mergeWait = _variantI ? 8192 : 255;
        Node[] nodes = _nodes;
        // While merging, the second node of a free block holds its size in units, or 0 once another block has absorbed it.
        int head = 0, tail = 0;
        long walked = 0;
        for (int index = 0; index < ClassCount; index++) {
            for (int block = _free[index], next; block != 0; block = next) {
                next = nodes[block].Link;
                nodes[block + 1].Link = ClassUnits[index];
                walked++;
                if (!_variantI) {
                    nodes[block].Link = head;
                    head = block;
                } else {
                    nodes[block].Link = 0;
                    if (tail == 0) head = block;
                    else nodes[tail].Link = block;
                    tail = block;
                }
            }
            _free[index] = _freeCount[index] = 0;
        }
        _budget.Charge(0, walked * UnitSize);

        int barrier = _gapLow == _gapHigh ? nodes.Length : _gapLow;
        for (int block = head; block != 0; block = nodes[block].Link) {
            int units = nodes[block + 1].Link;
            if (units == 0) continue;
            while (true) {
                int end = block + units * NodesPerUnit;
                if (end == barrier || end == nodes.Length || nodes[end].Count != FreeMark) break;
                int joint = units + nodes[end + 1].Link;
                if (!_variantI && joint >= 65536) break;
                nodes[end + 1].Link = 0;
                units = joint;
            }
            nodes[block + 1].Link = units;
        }

        // Shelving writes inside the merged blocks, so absorbed ones leave the list first.
        int kept = 0;
        for (int block = head; block != 0; block = nodes[block].Link) {
            if (nodes[block + 1].Link == 0) continue;
            if (kept == 0) head = block;
            else nodes[kept].Link = block;
            kept = block;
        }
        if (kept != 0) nodes[kept].Link = 0;
        for (int block = head, next; block != 0; block = next) {
            next = nodes[block].Link;
            int units = nodes[block + 1].Link, start = block;
            for (; units > LargestBlock; units -= LargestBlock, start += LargestBlock * NodesPerUnit) Push(start, LargestClass);
            Shelve(start, units);
        }
    }

    /// <summary>Cuts a block down to fewer units and returns where its entries are now.</summary>
    private int Shrink(int block, int units, int newUnits) {
        int index = ClassOfUnits[units], newIndex = ClassOfUnits[newUnits];
        if (index == newIndex) return block;
        if (_free[newIndex] != 0) {
            int moved = Pop(newIndex);
            Array.Copy(_nodes, block, _nodes, moved, newUnits * NodesPerUnit);
            Push(block, index);
            return moved;
        }
        int size = ClassUnits[newIndex];
        Shelve(block + size * NodesPerUnit, ClassUnits[index] - size);
        return block;
    }
}
