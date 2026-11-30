namespace OfficeIMO.Archives.Compression;

/// <summary>A deterministic greedy encoder for an independent 64 KiB LZ4 block.</summary>
internal sealed class Lz4BlockEncoder {
    internal const int BlockSize = 64 * 1024;
    internal const int MaximumEncodedSize = BlockSize + BlockSize / 255 + 16;
    private const int TableBits = 14;
    private const int MinimumMatch = 4;
    private const int FinalLiterals = 5;
    private const int LastMatchMargin = 12;
    private readonly int[] _lastPositions = new int[1 << TableBits];

    /// <summary>Writes LZ4 sequences with a final literal-only sequence. The caller may store the raw block.</summary>
    internal int Encode(byte[] source, int length, byte[] destination, CancellationToken token) {
        Array.Clear(_lastPositions, 0, _lastPositions.Length);
        int anchor = 0, input = 0, output = 0;
        while (input <= length - LastMatchMargin) {
            if ((input & 1023) == 0) token.ThrowIfCancellationRequested();
            uint prefix = ArchiveLittleEndian.Read32(source, input);
            int hash = (int)(unchecked(prefix * 2654435761U) >> (32 - TableBits));
            int candidate = _lastPositions[hash] - 1;
            _lastPositions[hash] = input + 1;
            if (candidate < 0 || ArchiveLittleEndian.Read32(source, candidate) != prefix) {
                input++;
                continue;
            }

            int match = MinimumMatch;
            while (input + match < length - FinalLiterals && source[candidate + match] == source[input + match]) match++;
            WriteSequence(source, anchor, input - anchor, input - candidate, match, destination, ref output);
            input += match;
            anchor = input;
        }
        token.ThrowIfCancellationRequested();
        WriteSequence(source, anchor, length - anchor, 0, 0, destination, ref output);
        return output;
    }

    private static void WriteSequence(byte[] source, int anchor, int literals, int distance, int match,
        byte[] destination, ref int offset) {
        int matchCode = match == 0 ? 0 : match - MinimumMatch;
        destination[offset++] = (byte)((Math.Min(15, literals) << 4) | Math.Min(15, matchCode));
        if (literals >= 15) WriteLength(literals - 15, destination, ref offset);
        Buffer.BlockCopy(source, anchor, destination, offset, literals);
        offset += literals;
        if (match == 0) return;
        ArchiveLittleEndian.Write16(destination, offset, (ushort)distance);
        offset += 2;
        if (matchCode >= 15) WriteLength(matchCode - 15, destination, ref offset);
    }

    private static void WriteLength(int length, byte[] destination, ref int offset) {
        while (length >= 255) {
            destination[offset++] = 255;
            length -= 255;
        }
        destination[offset++] = (byte)length;
    }
}
