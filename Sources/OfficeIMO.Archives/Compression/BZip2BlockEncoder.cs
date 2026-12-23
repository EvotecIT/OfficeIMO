#if NET8_0_OR_GREATER
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Archives.Compression;

/// <summary>Transforms and writes individual bzip2 blocks using workspace reused between blocks. Nothing carries over from
/// one block to the next, and a larger capacity than a block needs doesn't change its output.</summary>
internal sealed class BZip2BlockEncoder {
    private const int MaximumRunLength = 255;

    private readonly byte[] _runs;
    private readonly bool[] _used = new bool[256];
    private readonly ushort[] _byteMaps = new ushort[16];
    private readonly byte[] _moveToFront = new byte[256];
    private readonly ushort[] _tokens;
    private readonly BZip2BwtEncoder _bwt;
    private readonly BZip2HuffmanEncoder _huffman;

    internal BZip2BlockEncoder(int capacity, int iterations) {
        Capacity = capacity;
        _runs = new byte[capacity];
        _tokens = new ushort[capacity + 1];
        _bwt = new BZip2BwtEncoder(capacity);
        _huffman = new BZip2HuffmanEncoder(iterations);
    }

    internal int Capacity { get; }

    internal int WriteBlock(byte[] input, int count, BZip2BitEncoder output, CancellationToken token, out uint crc) {
        int length = EncodeRuns(input, count, out int consumed);
        crc = BZip2Crc.Complete(BZip2Crc.Append(BZip2Crc.Begin(), input, 0, consumed));
        int[] order = _bwt.Sort(_runs, length, token, out int origin);
        int liveBytes = PrepareSymbolMap();
        int tokenCount = EncodeTokens(order, length, liveBytes, token);

        output.Write(0x314159, 24);
        output.Write(0x265359, 24);
        output.Write(crc, 32);
        output.Write(0, 1); // Randomized flag.
        output.Write((uint)origin, 24);
        WriteSymbolMap(output);
        _huffman.Write(output, _tokens, tokenCount, liveBytes + 2, token);
        return consumed;
    }

    private int EncodeRuns(byte[] input, int count, out int consumed) {
        Array.Clear(_used, 0, _used.Length);
        int length = 0;
        int offset = 0;
        while (offset < count) {
            byte value = input[offset];
            int run = 1;
            while (run < MaximumRunLength && offset + run < count && input[offset + run] == value) run++;
            int literals = Math.Min(run, 4);
            int stored = run >= 4 ? 5 : literals;
            if (length + stored > _runs.Length) break;
            for (int i = 0; i < literals; i++) _runs[length++] = value;
            _used[value] = true;
            if (run >= 4) {
                byte remainder = (byte)(run - 4);
                _runs[length++] = remainder;
                _used[remainder] = true;
            }
            offset += run;
        }
        consumed = offset;
        return length;
    }

    private int PrepareSymbolMap() {
        // The last column of the cyclic sort has the same byte multiset as the RLE1 output.
        Array.Clear(_byteMaps, 0, _byteMaps.Length);
        int liveBytes = 0;
        for (int value = 0; value < _used.Length; value++) {
            if (!_used[value]) continue;
            _moveToFront[liveBytes++] = (byte)value;
            _byteMaps[value >> 4] |= (ushort)(0x8000 >> (value & 15));
        }
        return liveBytes;
    }

    private void WriteSymbolMap(BZip2BitEncoder output) {
        uint groupMap = 0;
        for (int group = 0; group < _byteMaps.Length; group++) {
            if (_byteMaps[group] != 0) groupMap |= 0x8000U >> group;
        }
        output.Write(groupMap, 16);
        foreach (ushort byteMap in _byteMaps) {
            if (byteMap != 0) output.Write(byteMap, 16);
        }
    }

    private int EncodeTokens(int[] order, int length, int liveBytes, CancellationToken token) {
        _huffman.Reset();
        int tokenCount = 0;
        int zeroRun = 0;
        for (int row = 0; row < length; row++) {
            if ((row & 4095) == 0) token.ThrowIfCancellationRequested();
            int start = order[row];
            byte value = _runs[start == 0 ? length - 1 : start - 1];
            if (value == _moveToFront[0]) {
                zeroRun++;
                continue;
            }

            EncodeZeroRun(zeroRun, ref tokenCount);
            zeroRun = 0;
            int rank = MoveToFront(value, liveBytes);
            AppendToken(rank + 1, ref tokenCount);
        }
        EncodeZeroRun(zeroRun, ref tokenCount);
        AppendToken(liveBytes + 1, ref tokenCount); // EOB.
        return tokenCount;
    }

    /// <summary>Moves a value that isn't in front to the front and returns where it was.</summary>
    private int MoveToFront(byte value, int liveBytes) {
        byte[] list = _moveToFront;
#if NET8_0_OR_GREATER
        // One pass over sixteen entries at a time: each block is stored one place up, carrying in the last entry of
        // the block before (the value itself for the first block), until the block holding the value. There only
        // the entries up to the value move, which drops the value from its old place.
        ref byte origin = ref System.Runtime.InteropServices.MemoryMarshal.GetArrayDataReference(list);
        Vector128<byte> wanted = Vector128.Create(value);
        Vector128<byte> lanes = Vector128.Create((byte)0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15);
        byte carry = value;
        for (int at = 0; ; at += 16) {
            Vector128<byte> block = Vector128.LoadUnsafe(ref origin, (nuint)at);
            Vector128<byte> shifted = Vector128.Shuffle(block, Vector128.Create((byte)0, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14)).WithElement(0, carry);
            uint matches = Vector128.Equals(block, wanted).ExtractMostSignificantBits();
            if (matches == 0) {
                shifted.StoreUnsafe(ref origin, (nuint)at);
                carry = block.GetElement(15);
                continue;
            }
            int lane = System.Numerics.BitOperations.TrailingZeroCount(matches);
            Vector128<byte> moved = Vector128.LessThanOrEqual(lanes, Vector128.Create((byte)lane));
            Vector128.ConditionalSelect(moved, shifted, block).StoreUnsafe(ref origin, (nuint)at);
            return at + lane;
        }
#else
        int rank = Array.IndexOf(list, value, 1, liveBytes - 1);
        Array.Copy(list, 0, list, 1, rank);
        list[0] = value;
        return rank;
#endif
    }

    private void EncodeZeroRun(int count, ref int tokenCount) {
        // Each token consumes the least-significant digit in bijective base two.
        while (count > 0) {
            count--;
            AppendToken(count & 1, ref tokenCount); // RUNA = 0, RUNB = 1.
            count >>= 1;
        }
    }

    private void AppendToken(int symbol, ref int tokenCount) {
        _tokens[tokenCount++] = (ushort)symbol;
        _huffman.Count(symbol);
    }
}
