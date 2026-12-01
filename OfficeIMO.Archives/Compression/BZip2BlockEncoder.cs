namespace OfficeIMO.Archives.Compression;

/// <summary>Transforms and writes individual bzip2 blocks using workspace reused throughout one member.</summary>
internal sealed class BZip2BlockEncoder {
    internal const int RawBlockCapacity = 80_000;
    private const int TransformedCapacity = (RawBlockCapacity / 4) * 5;
    private const int MaximumRunLength = 255;

    private readonly byte[] _runs = new byte[TransformedCapacity];
    private readonly bool[] _used = new bool[256];
    private readonly ushort[] _byteMaps = new ushort[16];
    private readonly byte[] _moveToFront = new byte[256];
    private readonly ushort[] _tokens = new ushort[TransformedCapacity + 1];
    private readonly BZip2BwtEncoder _bwt = new(TransformedCapacity);
    private readonly BZip2HuffmanEncoder _huffman = new();

    internal static int MaximumEncodedBits(int rawSize) {
        // RLE1 can add one byte per four inputs. Tokenization cannot add tokens beyond the final EOB.
        int tokens = rawSize + rawSize / 4 + 1;
        const int fields = 48 + 32 + 1 + 24; // Marker, CRC, randomized flag and origin.
        const int symbolMap = 16 + 16 * 16;
        return fields + symbolMap + BZip2HuffmanEncoder.MaximumEncodedBits(tokens);
    }

    internal void WriteBlock(byte[] input, int count, uint crc, BZip2BitEncoder output, CancellationToken token) {
        int length = EncodeRuns(input, count);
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
    }

    private int EncodeRuns(byte[] input, int count) {
        Array.Clear(_used, 0, _used.Length);
        int length = 0;
        int offset = 0;
        while (offset < count) {
            byte value = input[offset];
            int run = 1;
            while (run < MaximumRunLength && offset + run < count && input[offset + run] == value) run++;
            int literals = Math.Min(run, 4);
            for (int i = 0; i < literals; i++) _runs[length++] = value;
            _used[value] = true;
            if (run >= 4) {
                byte remainder = (byte)(run - 4);
                _runs[length++] = remainder;
                _used[remainder] = true;
            }
            offset += run;
        }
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
            int rank = Array.IndexOf(_moveToFront, value, 1, liveBytes - 1);
            AppendToken(rank + 1, ref tokenCount);
            Array.Copy(_moveToFront, 0, _moveToFront, 1, rank);
            _moveToFront[0] = value;
        }
        EncodeZeroRun(zeroRun, ref tokenCount);
        AppendToken(liveBytes + 1, ref tokenCount); // EOB.
        return tokenCount;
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
