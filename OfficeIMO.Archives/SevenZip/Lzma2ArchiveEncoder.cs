namespace OfficeIMO.Archives.SevenZip;

/// <summary>Deterministic LZMA2 encoding with independent 64 KiB chunks and bounded greedy matching.</summary>
internal sealed class Lzma2ArchiveEncoder : IDisposable {
    internal const int ChunkBytes = 1 << 16;
    internal const byte DictionaryProperty = 8; // 64 KiB
    private const byte ModelProperties = 93; // lc=3, lp=0, pb=2
    private const int PositionContexts = 16;
    private const int LiteralModelSize = 768;

    private readonly ushort[] _matches = new ushort[12 * PositionContexts];
    private readonly ushort[] _repeats = new ushort[12 * 4];
    private readonly ushort[] _distanceSlots = new ushort[4 * 64];
    private readonly ushort[] _smallDistances = new ushort[115];
    private readonly ushort[] _alignment = new ushort[16];
    private readonly ushort[] _lengthTiers = new ushort[2];
    private readonly ushort[] _positionLengths = new ushort[2 * PositionContexts * 8];
    private readonly ushort[] _longLengths = new ushort[256];
    private readonly ushort[] _literals = new ushort[8 * LiteralModelSize];
    private readonly int[] _matchAt = new int[ChunkBytes];
    private readonly MemoryStream _encoded = new(ChunkBytes);

    /// <summary>Writes a complete LZMA2 chunk and returns its packed size, including the chunk header.</summary>
    internal int WriteChunk(Stream destination, byte[] input, int count, CancellationToken token) {
        _encoded.SetLength(0);
        Array.Clear(_matchAt, 0, _matchAt.Length);
        ResetModels();
        Encode(input, count, token);
        if (_encoded.Length + 3 >= count) {
            destination.WriteByte(1); // Uncompressed with a dictionary reset.
            WriteSize(destination, count);
            destination.Write(input, 0, count);
            return count + 3;
        }

        destination.WriteByte(0xe0); // Compressed with dictionary, model and property reset.
        WriteSize(destination, count);
        WriteSize(destination, (int)_encoded.Length);
        destination.WriteByte(ModelProperties);
        _encoded.WriteTo(destination);
        return (int)_encoded.Length + 6;
    }

    private void Encode(byte[] input, int count, CancellationToken token) {
        var coder = new LzmaRangeEncoder(_encoded);
        int position = 0, state = 0, distance = 0, nextCancellation = 0;
        while (position < count) {
            if (position >= nextCancellation) { token.ThrowIfCancellationRequested(); nextCancellation = position + 4096; }
            int context = position & 3;
            int matchIndex = state * PositionContexts + context;
            int match = position + 2 < count ? _matchAt[Hash(input, position)] - 1 : -1;
            int length = MatchLength(input, count, position, match);
            if (length >= 4) {
                coder.Bit(_matches, matchIndex, 1);
                coder.Bit(_repeats, state * 4, 0); // A new distance, never a repeated-distance symbol.
                WriteLength(coder, context, length);
                distance = position - match - 1;
                WriteDistance(coder, length, (uint)distance);
                state = state < 7 ? 7 : 10;
            } else {
                coder.Bit(_matches, matchIndex, 0);
                WriteLiteral(coder, input, position, state, distance);
                state = state < 4 ? 0 : state - (state < 10 ? 3 : 6);
                length = 1;
            }
            int end = position + length;
            while (position < end) {
                if (position + 2 < count) _matchAt[Hash(input, position)] = position + 1;
                position++;
            }
        }
        coder.Finish();
        token.ThrowIfCancellationRequested();
    }

    private void WriteLiteral(LzmaRangeEncoder coder, byte[] input, int at, int state, int distance) {
        int previous = at == 0 ? 0 : input[at - 1];
        int start = (previous >> 5) * LiteralModelSize;
        int node = 1;
        int value = input[at];
        bool matched = state >= 7;
        int neighbour = matched ? input[at - distance - 1] : 0;
        for (int shift = 7; shift >= 0; shift--) {
            int bit = (value >> shift) & 1;
            int expected = (neighbour >> shift) & 1;
            int model = matched ? (expected + 1) * 256 : 0;
            coder.Bit(_literals, start + model + node, bit);
            node = 2 * node + bit;
            matched &= expected == bit;
        }
    }

    private void WriteLength(LzmaRangeEncoder coder, int context, int length) {
        coder.Bit(_lengthTiers, 0, length < 10 ? 0 : 1);
        if (length < 10) {
            coder.Tree(_positionLengths, context * 8, 3, length - 2);
            return;
        }
        coder.Bit(_lengthTiers, 1, length < 18 ? 0 : 1);
        if (length < 18) coder.Tree(_positionLengths, (PositionContexts + context) * 8, 3, length - 10);
        else coder.Tree(_longLengths, 0, 8, length - 18);
    }

    private void WriteDistance(LzmaRangeEncoder coder, int length, uint distance) {
        int tree = Math.Min(3, length - 2) * 64;
        if (distance < 4) { coder.Tree(_distanceSlots, tree, 6, (int)distance); return; }
        int bits = 1;
        while (distance >= (4u << bits)) bits++;
        int slot = 2 * (bits + 1) + (int)((distance >> bits) & 1);
        uint start = (uint)(2 + slot % 2) << bits;
        uint suffix = distance - start;
        coder.Tree(_distanceSlots, tree, 6, slot);
        if (slot < 14) coder.ReversedTree(_smallDistances, (int)start - slot, bits, suffix);
        else {
            coder.Bypass(bits - 4, suffix >> 4);
            coder.ReversedTree(_alignment, 0, 4, suffix & 15);
        }
    }

    private static int Hash(byte[] bytes, int position) =>
        ((bytes[position] * 251 + bytes[position + 1]) * 251 + bytes[position + 2]) & (ChunkBytes - 1);

    private static int MatchLength(byte[] bytes, int count, int position, int prior) {
        if (prior < 0) return 0;
        int length = 0;
        int maximum = Math.Min(273, count - position);
        while (length < maximum && bytes[prior + length] == bytes[position + length]) length++;
        return length;
    }

    private static void WriteSize(Stream output, int length) {
        int encoded = length - 1;
        output.WriteByte((byte)(encoded >> 8));
        output.WriteByte((byte)encoded);
    }

    private void ResetModels() {
        Center(_matches); Center(_repeats); Center(_distanceSlots); Center(_smallDistances); Center(_alignment);
        Center(_lengthTiers); Center(_positionLengths); Center(_longLengths); Center(_literals);
    }

    private static void Center(ushort[] model) {
        for (int index = 0; index < model.Length; index++) model[index] = 1024;
    }

    public void Dispose() => _encoded.Dispose();
}
