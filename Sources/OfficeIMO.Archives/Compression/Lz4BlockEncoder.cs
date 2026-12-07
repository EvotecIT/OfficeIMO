using System.Buffers.Binary;

namespace OfficeIMO.Archives.Compression;

/// <summary>Finds matches within the LZ4 history and emits one block of LZ4 sequences.</summary>
internal sealed class Lz4BlockEncoder {
    internal const int BlockSize = 64 * 1024;
    private const int TableBits = 16;
    private const int MinimumMatch = 4;
    private const int FinalLiterals = 5;
    private const int LastMatchMargin = 12;
    private const int Window = 64 * 1024;
    private readonly int[] _lastPositions = new int[1 << TableBits];
    private readonly int[] _previous = new int[Window];
    private readonly byte[] _source;
    private readonly int _depth;
    private readonly bool _linked;
    private readonly bool _lazy;
    private int _history;

    internal Lz4BlockEncoder(int blockSize, bool linked, ArchiveCompressionLevel level) {
        _source = new byte[blockSize + (linked ? Window - 1 : 0)];
        _linked = linked;
        _depth = level switch {
            ArchiveCompressionLevel.Fastest => 1,
            ArchiveCompressionLevel.Fast => 4,
            ArchiveCompressionLevel.Best => 96,
            ArchiveCompressionLevel.Smallest => 256,
            _ => 24
        };
        _lazy = _depth >= 96;
    }

    /// <summary>Writes sequences with a final literal-only sequence and retains history even for raw blocks.</summary>
    internal int Encode(byte[] source, int length, byte[] destination, CancellationToken token) {
        Array.Clear(_lastPositions, 0, _lastPositions.Length);
        int start = _history;
        int end = start + length;
        Buffer.BlockCopy(source, 0, _source, start, length);
        for (int position = 0; position < start && position + MinimumMatch <= end; position++)
            Insert(position);

        int anchor = start;
        int input = start;
        int output = 0;
        int nextCancellation = start;
        int lastStart = end - LastMatchMargin;
        int matchEnd = end - FinalLiterals;
        while (input <= lastStart) {
            if (input >= nextCancellation) {
                token.ThrowIfCancellationRequested();
                nextCancellation = input + 1024;
            }

            int candidate = Insert(input);
            int match = Find(input, candidate, matchEnd, out int distance);
            if (match < MinimumMatch) {
                input++;
                continue;
            }

            if (_lazy && input < lastStart && match < 512) {
                int next = input + 1;
                int nextMatch = Find(next, _lastPositions[Hash(next)] - 1, matchEnd, out _);
                // Deferring adds a literal but can save a whole offset and token on repeated short matches.
                if (nextMatch > match + 1) {
                    input++;
                    continue;
                }
            }

            WriteSequence(_source, anchor, input - anchor, distance, match, destination, ref output);
            int after = input + match;
            if (_depth > 1) {
                for (int position = input + 1; position < after && position <= lastStart; position++) Insert(position);
            }
            input = anchor = after;
        }

        token.ThrowIfCancellationRequested();
        WriteSequence(_source, anchor, end - anchor, 0, 0, destination, ref output);
        if (_linked) {
            _history = Math.Min(Window - 1, end);
            Buffer.BlockCopy(_source, end - _history, _source, 0, _history);
        }
        return output;
    }

    private int Insert(int position) {
        int hash = Hash(position);
        int previous = _lastPositions[hash] - 1;
        _lastPositions[hash] = position + 1;
        _previous[position & (Window - 1)] = previous;
        return previous;
    }

    private int Hash(int position) =>
        (int)(unchecked(ArchiveLittleEndian.Read32(_source, position) * 2654435761U) >> (32 - TableBits));

    private int Find(int input, int candidate, int end, out int distance) {
        int earliest = Math.Max(0, input - Window + 1);
        int best = MinimumMatch - 1;
        int maximum = end - input;
        uint prefix = ArchiveLittleEndian.Read32(_source, input);
        distance = 0;
        for (int depth = 0; candidate >= earliest && depth < _depth; depth++) {
            if (_source[candidate + best] == _source[input + best] &&
                ArchiveLittleEndian.Read32(_source, candidate) == prefix) {
                int length = MinimumMatch;
                while (length <= maximum - sizeof(ulong)
                    && BinaryPrimitives.ReadUInt64LittleEndian(_source.AsSpan(candidate + length, sizeof(ulong)))
                        == BinaryPrimitives.ReadUInt64LittleEndian(_source.AsSpan(input + length, sizeof(ulong)))) {
                    length += sizeof(ulong);
                }
                while (length < maximum && _source[candidate + length] == _source[input + length]) length++;
                if (length > best) {
                    best = length;
                    distance = input - candidate;
                    if (best == maximum) break;
                }
            }
            candidate = _previous[candidate & (Window - 1)];
        }
        return best;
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
