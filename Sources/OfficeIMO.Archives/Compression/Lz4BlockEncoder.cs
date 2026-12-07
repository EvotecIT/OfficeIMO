#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
#else
using System.Buffers.Binary;
#endif

namespace OfficeIMO.Archives.Compression;

/// <summary>Finds matches within the LZ4 history and emits one block of LZ4 sequences.</summary>
/// <remarks>
/// Fastest, Fast and Default keep one candidate per hash and probe less often the longer a run of literals gets, so
/// data that doesn't compress costs little. Best and Smallest search a chain of earlier positions with the same hash.
/// The tables hold stream positions rather than buffer offsets, so they carry across blocks without being cleared or
/// refilled: a candidate before the block (independent blocks) or outside the window (linked blocks) is ignored.
/// </remarks>
internal sealed class Lz4BlockEncoder {
    private const int TableBits = 16;
    private const int MinimumMatch = 4;
    private const int FinalLiterals = 5;
    private const int LastMatchMargin = 12;
    private const int Window = 64 * 1024;
    private const int MaximumDistance = Window - 1;
    // Stream positions are rebased before they can overflow; entries more than a window old are dropped then.
    private const int RebaseThreshold = 1 << 30;
    private readonly int[] _lastPositions = new int[1 << TableBits];
    // For each position in the window, how far back the previous position with the same hash is; zero ends the chain.
    private readonly ushort[] _previous;
    private readonly byte[] _source;
    private readonly int _depth;
    private readonly int _skipShift;
    private readonly bool _linked;
    private readonly bool _lazy;
    // A match this long ends the search.
    private readonly int _nice;
    private int _history;
    // Stream position of _source[0], plus one so that a zero table entry means "empty".
    private int _base = 1;

    internal Lz4BlockEncoder(int blockSize, bool linked, ArchiveCompressionLevel level) {
        _source = new byte[blockSize + (linked ? Window - 1 : 0)];
        _linked = linked;
        (_depth, _skipShift) = level switch {
            ArchiveCompressionLevel.Fastest => (1, 4),
            ArchiveCompressionLevel.Fast => (1, 5),
            ArchiveCompressionLevel.Best => (96, 0),
            ArchiveCompressionLevel.Smallest => (256, 0),
            _ => (1, 6)
        };
        _lazy = _depth >= 96;
        _nice = level == ArchiveCompressionLevel.Smallest ? int.MaxValue : 256;
        _previous = _depth > 1 ? new ushort[Window] : Array.Empty<ushort>();
    }

    /// <summary>Where the caller places the next block's bytes before calling <see cref="Encode"/>.</summary>
    internal ArraySegment<byte> Input => new(_source, _history, _source.Length - _history);

    /// <summary>
    /// Encodes the <paramref name="length"/> bytes written to <see cref="Input"/> as sequences ending with a literal-only
    /// sequence. The bytes stay in <see cref="Input"/> until <see cref="Complete"/>, so the caller can store them raw.
    /// </summary>
    internal int Encode(int length, byte[] destination, CancellationToken token) {
        int start = _history;
        int end = start + length;
        return _depth == 1
            ? EncodeGreedy(start, end, destination, token)
            : EncodeChained(start, end, destination, token);
    }

    /// <summary>Keeps the history the next linked block can match and frees <see cref="Input"/> for it.</summary>
    internal void Complete(int length) {
        int end = _history + length;
        if (_linked) {
            _history = Math.Min(MaximumDistance, end);
            Buffer.BlockCopy(_source, end - _history, _source, 0, _history);
            Advance(end - _history);
        } else {
            Advance(end);
        }
    }

    private void Advance(int shift) {
        _base += shift;
        if (_base < RebaseThreshold) return;
        // A multiple of the window keeps each position's slot in the chain table.
        int rebase = (_base - 1) & ~(Window - 1);
        Rebase(_lastPositions, rebase);
        _base -= rebase;
    }

    private static void Rebase(int[] table, int shift) {
        for (int index = 0; index < table.Length; index++) {
            int value = table[index] - shift;
            table[index] = value > 0 ? value : 0;
        }
    }

    private int EncodeGreedy(int start, int end, byte[] destination, CancellationToken token) {
        byte[] source = _source;
        int[] table = _lastPositions;
        int skipShift = _skipShift;
        int origin = _base;
        int lowest = _linked ? 0 : start;
        int anchor = start;
        int input = start;
        int output = 0;
        int lastStart = end - LastMatchMargin;
        int matchEnd = end - FinalLiterals;
        int nextCancellation = start + 16 * 1024;
        while (input <= lastStart) {
            if (input >= nextCancellation) {
                token.ThrowIfCancellationRequested();
                nextCancellation = input + 16 * 1024;
            }

            // Probe every position at first, then step further apart as the run of misses grows.
            int candidate;
            int attempts = 1 << skipShift;
            int next = input;
            while (true) {
                input = next;
                next = input + (attempts++ >> skipShift);
                if (input > lastStart) goto Done;
                ulong word = Load64(source, input);
                ref int slot = ref Slot(table, GreedyHash(word));
                candidate = slot - origin;
                slot = input + origin;
                if (candidate >= lowest && input - candidate <= MaximumDistance && Load32(source, candidate) == (uint)word) break;
            }

            while (input > anchor && candidate > lowest && Byte(source, input - 1) == Byte(source, candidate - 1)) {
                input--;
                candidate--;
            }
            int match = MinimumMatch + CommonLength(source, candidate + MinimumMatch, input + MinimumMatch, matchEnd);
            output = WriteMatch(source, anchor, input - anchor, input - candidate, match, destination, output);
            input += match;
            anchor = input;
            // The position two back from the match end often starts the next match.
            if (input <= lastStart) Slot(table, GreedyHash(Load64(source, input - 2))) = input - 2 + origin;
        }

    Done:
        token.ThrowIfCancellationRequested();
        return WriteSequence(source, anchor, end - anchor, 0, 0, destination, output);
    }

    private int EncodeChained(int start, int end, byte[] destination, CancellationToken token) {
        byte[] source = _source;
        int lowest = _linked ? 0 : start;
        int anchor = start;
        int input = start;
        int output = 0;
        int nextCancellation = start;
        int lastStart = end - LastMatchMargin;
        int matchEnd = end - FinalLiterals;
        // A match found while looking one position ahead, reused when the encoder moves there.
        int pending = -1, pendingMatch = 0, pendingDistance = 0;
        while (input <= lastStart) {
            if (input >= nextCancellation) {
                token.ThrowIfCancellationRequested();
                nextCancellation = input + 1024;
            }

            int match, distance;
            if (pending == input) {
                match = pendingMatch;
                distance = pendingDistance;
            } else {
                match = Find(input, Insert(input), lowest, matchEnd, out distance);
            }
            if (match < MinimumMatch) {
                // After a long run of misses the data is unlikely to repeat, so step further apart, but not so far
                // that compressible data after a long incompressible stretch goes unsearched.
                input += 1 + Math.Min((input - anchor) >> ChainedSkipShift, ChainedSkipLimit);
                continue;
            }

            int inserted = input;
            if (_lazy && input < lastStart && match < _nice) {
                int next = input + 1;
                int nextMatch = Find(next, Insert(next), lowest, matchEnd, out int nextDistance);
                inserted = next;
                // Deferring adds a literal but can save a whole offset and token on repeated short matches.
                if (nextMatch > match + 1) {
                    pending = next;
                    pendingMatch = nextMatch;
                    pendingDistance = nextDistance;
                    input = next;
                    continue;
                }
            }

            int after = input + match;
            // Literals just before the match may repeat the bytes before its source too.
            while (input > anchor && input - distance > lowest && Byte(source, input - 1) == Byte(source, input - 1 - distance)) {
                input--;
                match++;
            }
            output = WriteSequence(source, anchor, input - anchor, distance, match, destination, output);
            int last = Math.Min(after - 1, lastStart);
            for (int position = inserted + 1; position <= last; position++) Insert(position);
            input = anchor = after;
        }

        token.ThrowIfCancellationRequested();
        return WriteSequence(source, anchor, end - anchor, 0, 0, destination, output);
    }

    private int Insert(int position) {
        byte[] source = _source;
        ref int slot = ref Slot(_lastPositions, Hash(Load32(source, position)));
        int previous = slot;
        int current = position + _base;
        slot = current;
        int delta = current - previous;
        Unsafe16(current & (Window - 1)) = delta <= MaximumDistance ? (ushort)delta : (ushort)0;
        return previous - _base;
    }

    private const int GreedyBits = 16;
    private const int ChainedSkipShift = 7;
    private const int ChainedSkipLimit = 31;

    // Hashing five bytes rather than four leaves fewer false candidates on text and markup.
    private static int GreedyHash(ulong word) => (int)(unchecked((word << 24) * 889523592379UL) >> (64 - GreedyBits));

    private static int Hash(uint value) => (int)(unchecked(value * 2654435761U) >> (32 - TableBits));

    private int Find(int input, int candidate, int lowest, int end, out int distance) {
        byte[] source = _source;
        int earliest = Math.Max(lowest, input - MaximumDistance);
        int best = MinimumMatch - 1;
        int nice = Math.Min(_nice, end - input);
        uint prefix = Load32(source, input);
        distance = 0;
        for (int depth = 0; candidate >= earliest && depth < _depth; depth++) {
            // The bytes ending at the current best length must match first, or this candidate can't be longer.
            if (Load32(source, candidate + best - 3) == Load32(source, input + best - 3) && Load32(source, candidate) == prefix) {
                int length = MinimumMatch + CommonLength(source, candidate + MinimumMatch, input + MinimumMatch, end);
                if (length > best) {
                    best = length;
                    distance = input - candidate;
                    if (best >= nice) break;
                }
            }
            int step = Unsafe16((candidate + _base) & (Window - 1));
            if (step == 0) break;
            candidate -= step;
        }
        return best;
    }

    /// <summary>How many bytes match from <paramref name="earlier"/> and <paramref name="later"/>, stopping at <paramref name="end"/>.</summary>
#if NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
    private static int CommonLength(byte[] source, int earlier, int later, int end) {
        int start = later;
        while (later <= end - sizeof(ulong)) {
            ulong difference = Load64(source, earlier) ^ Load64(source, later);
            if (difference != 0) {
#if NET8_0_OR_GREATER
                return later - start + (System.Numerics.BitOperations.TrailingZeroCount(difference) >> 3);
#else
                while ((difference & 0xFF) == 0) { difference >>= 8; later++; }
                return later - start;
#endif
            }
            earlier += sizeof(ulong);
            later += sizeof(ulong);
        }
        while (later < end && source[earlier] == source[later]) {
            earlier++;
            later++;
        }
        return later - start;
    }

#if NET8_0_OR_GREATER
    // Hashes are shifted down to the table's bit count, so every index is inside the table.
    private static ref int Slot(int[] table, int hash) => ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(table), hash);
    private ref ushort Unsafe16(int index) => ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(_previous), index);

    // Callers keep every read inside _source: probes stop LastMatchMargin bytes before the end of the block.
    private static uint Load32(byte[] source, int offset) {
        uint value = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), offset));
        return BitConverter.IsLittleEndian ? value : System.Buffers.Binary.BinaryPrimitives.ReverseEndianness(value);
    }

    private static byte Byte(byte[] source, int offset) => Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), offset);

    private static ulong Load64(byte[] source, int offset) {
        ulong value = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), offset));
        return BitConverter.IsLittleEndian ? value : System.Buffers.Binary.BinaryPrimitives.ReverseEndianness(value);
    }
#else
    private static ref int Slot(int[] table, int hash) => ref table[hash];
    private ref ushort Unsafe16(int index) => ref _previous[index];
    private static byte Byte(byte[] source, int offset) => source[offset];
    private static uint Load32(byte[] source, int offset) => BinaryPrimitives.ReadUInt32LittleEndian(source.AsSpan(offset, sizeof(uint)));
    private static ulong Load64(byte[] source, int offset) => BinaryPrimitives.ReadUInt64LittleEndian(source.AsSpan(offset, sizeof(ulong)));
#endif

#if NET8_0_OR_GREATER
    /// <summary>
    /// <see cref="WriteSequence"/> for a sequence that ends in a match. The destination holds the worst-case encoding
    /// of the whole block (see <see cref="Lz4FrameWriteStream"/>), so the writes skip per-byte bounds checks.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int WriteMatch(byte[] source, int anchor, int literals, int distance, int match, byte[] destination, int offset) {
        ref byte output = ref MemoryMarshal.GetArrayDataReference(destination);
        int matchCode = match - MinimumMatch;
        int token = matchCode < 15 ? matchCode : 15;
        int tokenOffset = offset++;
        if (literals < 15) {
            token |= literals << 4;
        } else {
            token |= 0xF0;
            offset = WriteLength(literals - 15, destination, offset);
        }
        Unsafe.Add(ref output, tokenOffset) = (byte)token;
        if (literals <= 16 && anchor <= source.Length - 16 && offset <= destination.Length - 16) {
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref output, offset),
                Unsafe.ReadUnaligned<System.Runtime.Intrinsics.Vector128<byte>>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), anchor)));
        } else {
            Buffer.BlockCopy(source, anchor, destination, offset, literals);
        }
        offset += literals;
        Unsafe.Add(ref output, offset) = (byte)distance;
        Unsafe.Add(ref output, offset + 1) = (byte)(distance >> 8);
        offset += 2;
        if (matchCode >= 15) offset = WriteLength(matchCode - 15, destination, offset);
        return offset;
    }
#else
    private static int WriteMatch(byte[] source, int anchor, int literals, int distance, int match, byte[] destination, int offset) =>
        WriteSequence(source, anchor, literals, distance, match, destination, offset);
#endif

    private static int WriteSequence(byte[] source, int anchor, int literals, int distance, int match,
        byte[] destination, int offset) {
        int matchCode = match == 0 ? 0 : match - MinimumMatch;
        destination[offset++] = (byte)((Math.Min(15, literals) << 4) | Math.Min(15, matchCode));
        if (literals >= 15) offset = WriteLength(literals - 15, destination, offset);
#if NET8_0_OR_GREATER
        // Short runs copy a whole 16-byte vector when both buffers have room past the run.
        if (literals <= 16 && anchor <= source.Length - 16 && offset <= destination.Length - 16) {
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(destination), offset),
                Unsafe.ReadUnaligned<System.Runtime.Intrinsics.Vector128<byte>>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), anchor)));
        } else
#endif
        Buffer.BlockCopy(source, anchor, destination, offset, literals);
        offset += literals;
        if (match == 0) return offset;
        destination[offset] = (byte)distance;
        destination[offset + 1] = (byte)(distance >> 8);
        offset += 2;
        if (matchCode >= 15) offset = WriteLength(matchCode - 15, destination, offset);
        return offset;
    }

    private static int WriteLength(int length, byte[] destination, int offset) {
        while (length >= 255) {
            destination[offset++] = 255;
            length -= 255;
        }
        destination[offset++] = (byte)length;
        return offset;
    }
}
