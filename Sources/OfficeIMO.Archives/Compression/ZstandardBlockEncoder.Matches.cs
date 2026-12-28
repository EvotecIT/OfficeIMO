#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
#else
using System.Buffers.Binary;
#endif

namespace OfficeIMO.Archives.Compression;

/// <remarks>
/// Fastest probes one table of earlier positions by a six-byte hash. Fast and Default probe an eight-byte table first
/// and a five- or six-byte table after it, so long matches win over the nearest short one. These three probe less often the
/// longer a run of literals gets, so data that doesn't compress costs little. Best and Smallest search a chain of
/// earlier positions with the same four-byte hash, weigh the length of a match against the bits its distance takes, and
/// look one position ahead before taking it. Every level tries
/// the most recent offset first, because a repeated offset costs only a few bits.
/// The tables hold stream positions rather than buffer offsets, so they carry across blocks and history slides without
/// being cleared or refilled: a candidate that has left the buffer or the window is ignored.
/// </remarks>
internal sealed partial class ZstandardBlockEncoder {
    private const int MinimumMatch = 4;
    // Reads past the end of the block load whole words for hashing, so the buffer keeps this much spare space.
    private const int Slack = 16;
    // Stream positions are rebased before they can overflow, by a multiple of every chain table's size.
    private const int RebaseThreshold = 1 << 30;
    private const int RebaseUnit = 1 << 24;

    private enum Search { Single, Double, Chain }

    private readonly Search _search;
    private readonly bool _defaultSearch;
    private readonly int _skipShift;
    private readonly int _depth;
    private readonly int _nice;
    private int _longBits;
    private int _shortBits;
    private int[] _long = Array.Empty<int>();
    private int[] _short = Array.Empty<int>();
    // For each position in the chain's span, the previous stream position with the same hash.
    private int[] _chain = Array.Empty<int>();
    private int _chainMask;
    private int _capacity;
    private int _blockSize;
    private byte[] _source = Array.Empty<byte>();
    // Bytes of history before the next block.
    private int _end;
    // Stream position of _source[0], plus one so that a zero table entry means "empty".
    private int _base = 1;

    /// <summary>Where the caller places the next block, after the history; room for a whole block is made first.</summary>
    internal ArraySegment<byte> Input {
        get {
            if (_end + _blockSize + Slack > _source.Length) MakeRoom();
            return new ArraySegment<byte>(_source, _end, _blockSize);
        }
    }

    // How far the history has held content, so that only this much is cleared before it is given back.
    private int _historyUsed;

    /// <summary>Lets go of the history, which the next frame starts without.</summary>
    internal void ReleaseHistory() {
        byte[] history = _source;
        _source = Array.Empty<byte>();
        // The caller can have filled part of a block that was never encoded.
        int used = Math.Min(history.Length, Math.Max(_historyUsed, _end + _blockSize));
        _historyUsed = 0;
        if (!_pooled || history.Length == 0) return;
        Array.Clear(history, 0, used);
        System.Buffers.ArrayPool<byte>.Shared.Return(history);
    }

    private void GrowHistory(int capacity) {
        byte[] grown = _pooled ? System.Buffers.ArrayPool<byte>.Shared.Rent(capacity) : ArchiveBuffers.Allocate(capacity);
        Buffer.BlockCopy(_source, 0, grown, 0, _end);
        ReleaseHistory();
        _source = grown;
        _historyUsed = _end;
    }

    private void MakeRoom() {
        int needed = _end + _blockSize + Slack;
        // Pools hand out powers of two, so a pooled history keeps no more than the window and as much again.
        int complete = _pooled ? Math.Max(2 * _window, _window + _blockSize + Slack) : _capacity;
        if (needed <= complete) {
            GrowHistory(Math.Min(complete, Math.Max(needed, 4 * _source.Length)));
            return;
        }
        // Keep one window of history: the buffer holds two, so this copy happens once per window of input.
        int keep = Math.Min(_end, _window);
        int shift = _end - keep;
        Buffer.BlockCopy(_source, shift, _source, 0, keep);
        _end = keep;
        Advance(shift);
        // A pooled history that started just over the window, behind a short dictionary, can still be too short.
        if (_end + _blockSize + Slack > _source.Length) GrowHistory(_end + _blockSize + Slack);
    }

    /// <summary>Adds the first <paramref name="length"/> bytes of history to the tables the level searches. Positions
    /// whose hash would read past the history are left out.</summary>
    private void IndexHistory(int length) {
        byte[] source = _source;
        int origin = _base;
        switch (_search) {
            case Search.Single:
                for (int position = 0; position + sizeof(ulong) <= length; position++)
                    Slot(_short, Hash6(Load64(source, position), _shortBits)) = position + origin;
                break;
            case Search.Double:
                for (int position = 0; position + sizeof(ulong) <= length; position++) {
                    ulong word = Load64(source, position);
                    Slot(_long, Hash8(word, _longBits)) = position + origin;
                    Slot(_short, ShortHash(word, _shortBits, _defaultSearch)) = position + origin;
                }
                break;
            default:
                for (int position = 0; position + sizeof(uint) <= length; position++) Insert(position);
                break;
        }
    }

    private void Advance(int shift) {
        _base += shift;
        if (_base < RebaseThreshold) return;
        int rebase = (_base - 1) & ~(RebaseUnit - 1);
        Rebase(_long, rebase);
        Rebase(_short, rebase);
        Rebase(_chain, rebase);
        _base -= rebase;
    }

    private static void Rebase(int[] table, int shift) {
        for (int index = 0; index < table.Length; index++) {
            int value = table[index] - shift;
            table[index] = value > 0 ? value : 0;
        }
    }

    /// <summary>Finds the block's matches; each sequence holds its match distance until <see cref="CodeSequences"/>.</summary>
    private int FindSequences(int start, int end, int rep, out int literals) {
        int count;
        int anchor = _search switch {
            Search.Single => FindSingle(start, end, rep, out count, out literals),
            Search.Double => FindDouble(start, end, rep, out count, out literals),
            _ => FindChained(start, end, rep, out count, out literals)
        };
        int tail = end - anchor;
        Buffer.BlockCopy(_source, anchor, _literals, literals, tail);
        literals += tail;
        return count;
    }

    private int FindSingle(int start, int end, int rep, out int count, out int literals) {
        Sequence[] sequences = _sequences;
        byte[] literalBuffer = _literals;
        int found = 0, copied = 0;
        byte[] source = _source;
        int[] table = _short;
        int bits = _shortBits;
        int origin = _base;
        int window = _window;
        int skipShift = _skipShift;
        int anchor = start;
        int input = start;
        int lastStart = end - sizeof(ulong);
        while (input <= lastStart) {
            int candidate, matchStart;
            int attempts = 1 << skipShift;
            while (true) {
                ulong word = Load64(source, input);
                ref int slot = ref Slot(table, Hash6(word, bits));
                candidate = slot - origin;
                slot = input + origin;
                int repeated = input + 1 - rep;
                // A dictionary's repeat offset can reach past the window, which the decoder allows only before output fills it.
                if (rep < window && repeated >= 0 && Load32(source, repeated) == (uint)(word >> 8)) {
                    matchStart = input + 1;
                    candidate = repeated;
                    break;
                }
                if (candidate >= 0 && input - candidate < window && Load32(source, candidate) == (uint)word) {
                    matchStart = input;
                    break;
                }
                input += attempts++ >> skipShift;
                if (input > lastStart) goto Done;
            }

            int length = Extend(source, ref matchStart, ref candidate, anchor, end, MinimumMatch);
            rep = matchStart - candidate;
            Record(source, literalBuffer, sequences, ref found, ref copied, anchor, matchStart, rep, length);
            input = anchor = matchStart + length;
            if (input <= lastStart) {
                Slot(table, Hash6(Load64(source, matchStart + 2), bits)) = matchStart + 2 + origin;
                Slot(table, Hash6(Load64(source, input - 2), bits)) = input - 2 + origin;
            }
        }
            Done:
        count = found;
        literals = copied;
        return anchor;
    }

    private int FindDouble(int start, int end, int rep, out int count, out int literals) {
        Sequence[] sequences = _sequences;
        byte[] literalBuffer = _literals;
        int found = 0, copied = 0;
        byte[] source = _source;
        int[] longTable = _long;
        int[] shortTable = _short;
        int longBits = _longBits;
        int shortBits = _shortBits;
        bool defaultSearch = _defaultSearch;
        int origin = _base;
        int window = _window;
        int skipShift = _skipShift;
        int anchor = start;
        int input = start, second = 0;
        // The look-ahead probe reads a word one byte further.
        int lastStart = end - sizeof(ulong) - 1;
        while (input <= lastStart) {
            int candidate, matchStart, known;
            int attempts = 1 << skipShift;
            while (true) {
                ulong word = Load64(source, input);
                ref int longSlot = ref Slot(longTable, Hash8(word, longBits));
                ref int shortSlot = ref Slot(shortTable, ShortHash(word, shortBits, defaultSearch));
                int longCandidate = longSlot - origin;
                int shortCandidate = shortSlot - origin;
                longSlot = shortSlot = input + origin;
                int repeated = input + 1 - rep;
                // A dictionary's repeat offset can reach past the window, which the decoder allows only before output fills it.
                if (rep < window && repeated >= 0 && Load32(source, repeated) == (uint)(word >> 8)) {
                    matchStart = input + 1;
                    candidate = repeated;
                    known = MinimumMatch;
                    break;
                }
                if (longCandidate >= 0 && input - longCandidate < window && Load64(source, longCandidate) == word) {
                    matchStart = input;
                    candidate = longCandidate;
                    known = sizeof(ulong);
                    break;
                }
                if (shortCandidate >= 0 && input - shortCandidate < window && Load32(source, shortCandidate) == (uint)word) {
                    // A long match one byte later usually beats the short one here.
                    int next = input + 1;
                    ulong nextWord = Load64(source, next);
                    ref int nextSlot = ref Slot(longTable, Hash8(nextWord, longBits));
                    int nextCandidate = nextSlot - origin;
                    nextSlot = next + origin;
                    if (nextCandidate >= 0 && next - nextCandidate < window && Load64(source, nextCandidate) == nextWord) {
                        matchStart = next;
                        candidate = nextCandidate;
                        known = sizeof(ulong);
                    } else {
                        matchStart = input;
                        candidate = shortCandidate;
                        known = MinimumMatch;
                    }
                    break;
                }
                input += attempts++ >> skipShift;
                if (input > lastStart) goto Done;
            }

            int length = Extend(source, ref matchStart, ref candidate, anchor, end, known);
            int oldRep = rep;
            rep = matchStart - candidate;
            if (oldRep != rep || matchStart == anchor) second = oldRep;
            Record(source, literalBuffer, sequences, ref found, ref copied, anchor, matchStart, rep, length);
            input = anchor = matchStart + length;
            if (input <= lastStart) {
                int inside = matchStart + 2;
                ulong insideWord = Load64(source, inside);
                Slot(longTable, Hash8(insideWord, longBits)) = inside + origin;
                Slot(longTable, Hash8(Load64(source, input - 2), longBits)) = input - 2 + origin;
                if (!defaultSearch) {
                    Slot(shortTable, ShortHash(insideWord, shortBits, defaultSearch)) = inside + origin;
                    Slot(shortTable, ShortHash(Load64(source, input - 1), shortBits, defaultSearch)) = input - 1 + origin;
                    continue;
                }
                // With no intervening literals the second distance gets the
                // shortest repeat code. Alternating strides can continue directly.
                while (second > 0 && second < window && input >= second && input <= lastStart &&
                       Load32(source, input) == Load32(source, input - second)) {
                    int repeatedLength = 4 + CommonLength(source, input - second + 4, input + 4, end);
                    sequences[found++] = new Sequence(0, repeatedLength, second);
                    (rep, second) = (second, rep);
                    Slot(longTable, Hash8(Load64(source, input), longBits)) = input + origin;
                    input = anchor = input + repeatedLength;
                }
            }
        }
            Done:
        count = found;
        literals = copied;
        return anchor;
    }

    private int FindChained(int start, int end, int rep, out int count, out int literals) {
        Sequence[] sequences = _sequences;
        byte[] literalBuffer = _literals;
        int found = 0, copied = 0;
        byte[] source = _source;
        int anchor = start;
        int input = start;
        int lastStart = end - sizeof(ulong);
        // Positions before this one are already in the hash chains.
        int indexed = start;
        while (input <= lastStart) {
            int length = Find(input, end, rep, ref indexed, out int distance);
            int gain = length < MinimumMatch ? 0 : Gain(length, distance, rep);
            if (gain <= 0) {
                input++;
                continue;
            }
            // Look ahead while the next position can still find a better match.
            while (input < lastStart && length < _nice && length < end - input - 1) {
                int nextLength = Find(input + 1, end, rep, ref indexed, out int nextDistance);
                int nextGain = nextLength < MinimumMatch ? 0 : Gain(nextLength, nextDistance, rep);
                if (nextGain <= gain + 2) break;
                input++;
                length = nextLength;
                distance = nextDistance;
                gain = nextGain;
            }

            int matchStart = input;
            int candidate = input - distance;
            length = Extend(source, ref matchStart, ref candidate, anchor, end, length);
            rep = distance;
            Record(source, literalBuffer, sequences, ref found, ref copied, anchor, matchStart, rep, length);
            input = anchor = matchStart + length;
        }
        int last = Math.Min(end, lastStart + 1);
        while (indexed < last) Insert(indexed++);
        count = found;
        literals = copied;
        return anchor;
    }

    /// <summary>The longest match at <paramref name="input"/>, after indexing every position up to it.</summary>
    private int Find(int input, int end, int rep, ref int indexed, out int distance) {
        while (indexed < input) Insert(indexed++);
        int candidate = Insert(indexed++);
        byte[] source = _source;
        int limit = Math.Max(0, input - _window + 1);
        // A chain slot is reused after this many positions, so only candidates inside that span have a valid link.
        int linked = input - _chainMask - 1;
        int best = MinimumMatch - 1;
        int nice = Math.Min(_nice, end - input);
        uint prefix = Load32(source, input);
        distance = 0;
        int gain = int.MinValue;
        int repeated = input - rep;
        if (rep < _window && repeated >= 0 && Load32(source, repeated) == prefix) {
            best = MinimumMatch + CommonLength(source, repeated + MinimumMatch, input + MinimumMatch, end);
            distance = rep;
            if (best >= nice) return best;
            gain = Gain(best, distance, rep);
        }
        int origin = _base;
        for (int depth = _depth; candidate >= limit && depth > 0; depth--) {
            // The bytes ending at the current best length must match first, or this candidate can't be longer.
            if (Load32(source, candidate + best - 3) == Load32(source, input + best - 3) && Load32(source, candidate) == prefix) {
                int length = MinimumMatch + CommonLength(source, candidate + MinimumMatch, input + MinimumMatch, end);
                if (length > best) {
                    // The best so far must match in its last bytes, so a longer match that doesn't pay for its distance is
                    // passed over without giving up the shorter one.
                    int gained = Gain(length, input - candidate, rep);
                    if (gained > gain || length >= nice) {
                        best = length;
                        distance = input - candidate;
                        gain = gained;
                        if (best >= nice) break;
                    }
                }
            }
            if (candidate <= linked) break;
            candidate = Slot(_chain, (candidate + origin) & _chainMask) - origin;
        }
        return best;
    }

    /// <summary>Roughly the bits a match saves: what its bytes would cost as literals, less what its length and distance cost.</summary>
    private static int Gain(int length, int distance, int rep) => 4 * length - (distance == rep ? 1 : Log2((uint)distance) + 3);

    private int Insert(int position) {
        ref int slot = ref Slot(_short, Hash4(Load32(_source, position), _shortBits));
        int previous = slot;
        int current = position + _base;
        slot = current;
        Slot(_chain, current & _chainMask) = previous;
        return previous - _base;
    }

    /// <summary>Extends a match of <paramref name="known"/> bytes forward to <paramref name="end"/> and back to <paramref name="anchor"/>.</summary>
    private static int Extend(byte[] source, ref int matchStart, ref int candidate, int anchor, int end, int known) {
        int length = known + CommonLength(source, candidate + known, matchStart + known, end);
        while (matchStart > anchor && candidate > 0 && Byte(source, matchStart - 1) == Byte(source, candidate - 1)) {
            matchStart--;
            candidate--;
            length++;
        }
        return length;
    }

#if NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
    private static void Record(byte[] source, byte[] literalBuffer, Sequence[] sequences, ref int count, ref int literals,
        int anchor, int matchStart, int distance, int length) {
        int literalLength = matchStart - anchor;
        CopyLiterals(source, anchor, literalBuffer, literals, literalLength);
        literals += literalLength;
        sequences[count++] = new Sequence(literalLength, length, distance);
    }

    /// <summary>Turns each sequence's distance into its offset value, repeat codes included, and codes its lengths.</summary>
    private void CodeSequences(int count, ref RepeatOffsets repeats) {
        Sequence[] sequences = _sequences;
        byte[] literalCodes = _literalCodes, matchCodes = _matchCodes, offsetCodes = _offsetCodes;
        int[] literalCounts = _literalLengthCounts, matchCounts = _matchLengthCounts, offsetCounts = _offsetCounts;
        Array.Clear(literalCounts, 0, literalCounts.Length);
        Array.Clear(matchCounts, 0, matchCounts.Length);
        Array.Clear(offsetCounts, 0, offsetCounts.Length);
        for (int index = 0; index < count; index++) {
            ref Sequence sequence = ref sequences[index];
            int offset = repeats.Encode(sequence.Offset, sequence.Literals);
            sequence.Offset = offset;
            byte literalCode = LiteralLengthCode(sequence.Literals);
            byte matchCode = MatchLengthCode(sequence.Length);
            byte offsetCode = (byte)Log2((uint)offset);
            literalCodes[index] = literalCode;
            matchCodes[index] = matchCode;
            offsetCodes[index] = offsetCode;
            literalCounts[literalCode]++;
            matchCounts[matchCode]++;
            offsetCounts[offsetCode]++;
        }
    }

    /// <summary>Copies literals; short runs move as one 16-byte vector into the spare space after them.</summary>
#if NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
    private static void CopyLiterals(byte[] source, int from, byte[] literals, int to, int length) {
#if NET8_0_OR_GREATER
        if (length <= 16) {
            // The source keeps Slack bytes after the block and the literal buffer 16 spare bytes, so both stay in range.
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(literals), to),
                Unsafe.ReadUnaligned<System.Runtime.Intrinsics.Vector128<byte>>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), from)));
            return;
        }
#endif
        Buffer.BlockCopy(source, from, literals, to, length);
    }

    private static int Hash4(uint value, int bits) => (int)(unchecked(value * 2654435761U) >> (32 - bits));
    private static int Hash5(ulong word, int bits) => (int)(unchecked((word << 24) * 889523592379UL) >> (64 - bits));
    private static int ShortHash(ulong word, int bits, bool six) => six ? Hash6(word, bits) : Hash5(word, bits);
    private static int Hash6(ulong word, int bits) => (int)(unchecked((word << 16) * 227718039650203UL) >> (64 - bits));
    private static int Hash8(ulong word, int bits) => (int)(unchecked(word * 0xCF1BBCDCB7A56463UL) >> (64 - bits));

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
    // Hashes are shifted down to the table's bit count and chain slots are masked, so every index is inside its table.
    private static ref int Slot(int[] table, int index) => ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(table), index);

    // Callers keep every read inside _source: loads start at most a word before the block end, and Slack follows it.
    private static uint Load32(byte[] source, int offset) {
        uint value = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), offset));
        return BitConverter.IsLittleEndian ? value : System.Buffers.Binary.BinaryPrimitives.ReverseEndianness(value);
    }

    private static ulong Load64(byte[] source, int offset) {
        ulong value = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), offset));
        return BitConverter.IsLittleEndian ? value : System.Buffers.Binary.BinaryPrimitives.ReverseEndianness(value);
    }

    private static byte Byte(byte[] source, int offset) => Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(source), offset);
#else
    private static ref int Slot(int[] table, int index) => ref table[index];
    private static uint Load32(byte[] source, int offset) => BinaryPrimitives.ReadUInt32LittleEndian(source.AsSpan(offset, sizeof(uint)));
    private static ulong Load64(byte[] source, int offset) => BinaryPrimitives.ReadUInt64LittleEndian(source.AsSpan(offset, sizeof(ulong)));
    private static byte Byte(byte[] source, int offset) => source[offset];
#endif

    private struct RepeatOffsets {
        private int _second;
        private int _third;

        internal RepeatOffsets(int first, int second, int third) {
            First = first;
            _second = second;
            _third = third;
        }

        /// <summary>The most recent offset, which a match after at least one literal can repeat for a few bits.</summary>
        internal int First { get; private set; }

        internal int Encode(int distance, int literals) {
            bool followsMatch = literals == 0;
            if (!followsMatch && distance == First) return 1;
            if (distance == _second) {
                _second = First;
                First = distance;
                return followsMatch ? 1 : 2;
            }
            int code = distance == _third ? (followsMatch ? 2 : 3)
                : followsMatch && distance == First - 1 ? 3 : distance + 3;
            _third = _second;
            _second = First;
            First = distance;
            return code;
        }
    }
}
