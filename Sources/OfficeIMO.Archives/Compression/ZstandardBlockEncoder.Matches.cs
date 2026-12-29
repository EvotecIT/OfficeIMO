using System.Buffers.Binary;
using System.Runtime.CompilerServices;
#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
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
    // The hash tables of the levels without chains hold a position above some more bits of its hash. When these differ, the
    // candidate is ruled out without a look at its bytes, which are often not in the processor's cache.
    private const int TagBits = 8;
    // Stream positions are rebased before they can overflow: with a tag they have 24 bits, and two of these windows and a
    // block after the threshold still fit. A chain's positions move by a multiple of every chain table's size.
    private const int TaggedWindow = 1 << 21;
    private const int TaggedRebaseThreshold = 1 << 23;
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

    /// <summary>How much input follows the next block as far as the caller knows, so that the history needn't grow in steps.</summary>
    internal long ExpectedInput { get; set; }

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
            GrowHistory((int)Math.Min(complete, Math.Max(Math.Max(needed, 4L * _source.Length), needed + ExpectedInput)));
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
        if (length == 0) return;
        ref byte source = ref _source[0];
        int origin = _base;
        switch (_search) {
            case Search.Single:
                for (int position = 0; position + sizeof(ulong) <= length; position++)
                    Put(ref _short[0], Hash6(Load64(ref source, position), TaggedShift(_shortBits)), position + origin);
                break;
            case Search.Double:
                for (int position = 0; position + sizeof(ulong) <= length; position++) {
                    ulong word = Load64(ref source, position);
                    Put(ref _long[0], Hash8(word, TaggedShift(_longBits)), position + origin);
                    Put(ref _short[0], ShortHash(word, TaggedShift(_shortBits), _defaultSearch), position + origin);
                }
                break;
            default:
                for (int position = 0; position + sizeof(uint) <= length; position++) Insert(position);
                break;
        }
    }

    private void Advance(int shift) {
        _base += shift;
        bool chained = _search == Search.Chain;
        if (_base < (chained ? RebaseThreshold : TaggedRebaseThreshold)) return;
        int rebase = chained ? (_base - 1) & ~(RebaseUnit - 1) : _base - 1;
        // A tag stays where it is, because only whole positions are subtracted.
        uint step = (uint)rebase << (chained ? 0 : TagBits), first = chained ? 1U : 1U << TagBits;
        Rebase(_long, step, first);
        Rebase(_short, step, first);
        Rebase(_chain, step, first);
        _base -= rebase;
    }

    private static void Rebase(int[] table, uint shift, uint first) {
        for (int index = 0; index < table.Length; index++) {
            uint value = (uint)table[index];
            table[index] = value >= shift + first ? (int)(value - shift) : 0;
        }
    }

    /// <summary>Finds the block's matches; each sequence holds its match distance until <see cref="CodeSequences"/>.</summary>
    private int FindSequences(int start, int end, int rep, out int literals) {
        int count;
        int anchor = _search switch {
            Search.Single => FindSingle(start, end, rep, out count, out literals),
            Search.Double when _defaultSearch => FindDouble<DefaultLevel>(start, end, rep, out count, out literals),
            Search.Double => FindDouble<FastLevel>(start, end, rep, out count, out literals),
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
        ref byte source = ref _source[0];
        ref int table = ref _short[0];
        int shift = TaggedShift(_shortBits);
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
                ulong word = Load64(ref source, input);
                uint hash = Hash6(word, shift);
                uint entry = Replace(ref table, hash, input + origin);
                int repeated = input + 1 - rep;
                // A dictionary's repeat offset can reach past the window, which the decoder allows only before output fills it.
                if (rep < window && repeated >= 0 && Load32(ref source, repeated) == (uint)(word >> 8)) {
                    matchStart = input + 1;
                    candidate = repeated;
                    break;
                }
                candidate = (int)(entry >> TagBits) - origin;
                if ((byte)entry == (byte)hash && candidate >= 0 && input - candidate < window && Load32(ref source, candidate) == (uint)word) {
                    matchStart = input;
                    break;
                }
                input += attempts++ >> skipShift;
                if (input > lastStart) goto Done;
            }

            int length = Extend(ref source, ref matchStart, ref candidate, anchor, end, MinimumMatch);
            rep = matchStart - candidate;
            Record(ref source, literalBuffer, sequences, ref found, ref copied, anchor, matchStart, rep, length);
            input = anchor = matchStart + length;
            if (input <= lastStart) {
                Put(ref table, Hash6(Load64(ref source, matchStart + 2), shift), matchStart + 2 + origin);
                Put(ref table, Hash6(Load64(ref source, input - 2), shift), input - 2 + origin);
            }
        }
            Done:
        count = found;
        literals = copied;
        return anchor;
    }

    // The level as a type, so that its loop is compiled without the other's choices.
    private readonly struct DefaultLevel { }
    private readonly struct FastLevel { }

    private int FindDouble<TLevel>(int start, int end, int rep, out int count, out int literals) where TLevel : struct {
        Sequence[] sequences = _sequences;
        byte[] literalBuffer = _literals;
        int found = 0, copied = 0;
        ref byte source = ref _source[0];
        ref int longTable = ref _long[0];
        ref int shortTable = ref _short[0];
        int longShift = TaggedShift(_longBits);
        int shortShift = TaggedShift(_shortBits);
        bool defaultSearch = typeof(TLevel) == typeof(DefaultLevel);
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
                ulong word = Load64(ref source, input);
                uint longHash = Hash8(word, longShift), shortHash = ShortHash(word, shortShift, defaultSearch);
                uint longEntry = Replace(ref longTable, longHash, input + origin), shortEntry = Replace(ref shortTable, shortHash, input + origin);
                int repeated = input + 1 - rep;
                // A dictionary's repeat offset can reach past the window, which the decoder allows only before output fills it.
                if (rep < window && repeated >= 0 && Load32(ref source, repeated) == (uint)(word >> 8)) {
                    matchStart = input + 1;
                    candidate = repeated;
                    known = MinimumMatch;
                    break;
                }
                candidate = (int)(longEntry >> TagBits) - origin;
                if ((byte)longEntry == (byte)longHash && candidate >= 0 && input - candidate < window && Load64(ref source, candidate) == word) {
                    matchStart = input;
                    known = sizeof(ulong);
                    break;
                }
                int shortCandidate = (int)(shortEntry >> TagBits) - origin;
                if ((byte)shortEntry == (byte)shortHash && shortCandidate >= 0 && input - shortCandidate < window && Load32(ref source, shortCandidate) == (uint)word) {
                    // A long match one byte later usually beats the short one here.
                    int next = input + 1;
                    ulong nextWord = Load64(ref source, next);
                    uint nextHash = Hash8(nextWord, longShift);
                    uint nextEntry = Replace(ref longTable, nextHash, next + origin);
                    int nextCandidate = (int)(nextEntry >> TagBits) - origin;
                    if ((byte)nextEntry == (byte)nextHash && nextCandidate >= 0 && next - nextCandidate < window && Load64(ref source, nextCandidate) == nextWord) {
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

            int length = Extend(ref source, ref matchStart, ref candidate, anchor, end, known);
            int oldRep = rep;
            rep = matchStart - candidate;
            if (oldRep != rep || matchStart == anchor) second = oldRep;
            Record(ref source, literalBuffer, sequences, ref found, ref copied, anchor, matchStart, rep, length);
            input = anchor = matchStart + length;
            if (input <= lastStart) {
                int inside = matchStart + 2;
                ulong insideWord = Load64(ref source, inside);
                Put(ref longTable, Hash8(insideWord, longShift), inside + origin);
                Put(ref longTable, Hash8(Load64(ref source, input - 2), longShift), input - 2 + origin);
                if (!defaultSearch) {
                    Put(ref shortTable, ShortHash(insideWord, shortShift, defaultSearch), inside + origin);
                    Put(ref shortTable, ShortHash(Load64(ref source, input - 1), shortShift, defaultSearch), input - 1 + origin);
                    continue;
                }
                // With no intervening literals the second distance gets the
                // shortest repeat code. Alternating strides can continue directly.
                while (second > 0 && second < window && input >= second && input <= lastStart &&
                       Load32(ref source, input) == Load32(ref source, input - second)) {
                    int repeatedLength = 4 + CommonLength(ref source, input - second + 4, input + 4, end);
                    sequences[found++] = new Sequence(0, repeatedLength, second);
                    (rep, second) = (second, rep);
                    Put(ref longTable, Hash8(Load64(ref source, input), longShift), input + origin);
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
        ref byte source = ref _source[0];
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
            length = Extend(ref source, ref matchStart, ref candidate, anchor, end, length);
            rep = distance;
            Record(ref source, literalBuffer, sequences, ref found, ref copied, anchor, matchStart, rep, length);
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
        ref byte source = ref _source[0];
        int limit = Math.Max(0, input - _window + 1);
        // A chain slot is reused after this many positions, so only candidates inside that span have a valid link.
        int linked = input - _chainMask - 1;
        int best = MinimumMatch - 1;
        int nice = Math.Min(_nice, end - input);
        uint prefix = Load32(ref source, input);
        distance = 0;
        int gain = int.MinValue;
        int repeated = input - rep;
        if (rep < _window && repeated >= 0 && Load32(ref source, repeated) == prefix) {
            best = MinimumMatch + CommonLength(ref source, repeated + MinimumMatch, input + MinimumMatch, end);
            distance = rep;
            if (best >= nice) return best;
            gain = Gain(best, distance, rep);
        }
        int origin = _base;
        for (int depth = _depth; candidate >= limit && depth > 0; depth--) {
            // The bytes ending at the current best length must match first, or this candidate can't be longer.
            if (Load32(ref source, candidate + best - 3) == Load32(ref source, input + best - 3) && Load32(ref source, candidate) == prefix) {
                int length = MinimumMatch + CommonLength(ref source, candidate + MinimumMatch, input + MinimumMatch, end);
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
        ref int slot = ref Slot(_short, Hash4(Load32(ref _source[0], position), _shortBits));
        int previous = slot;
        int current = position + _base;
        slot = current;
        Slot(_chain, current & _chainMask) = previous;
        return previous - _base;
    }

    /// <summary>Extends a match of <paramref name="known"/> bytes forward to <paramref name="end"/> and back to <paramref name="anchor"/>.</summary>
    private static int Extend(ref byte source, ref int matchStart, ref int candidate, int anchor, int end, int known) {
        int length = known + CommonLength(ref source, candidate + known, matchStart + known, end);
        int before = CommonBefore(ref source, candidate, matchStart, Math.Min(matchStart - anchor, candidate));
        matchStart -= before;
        candidate -= before;
        return length + before;
    }

    /// <summary>How many bytes match before <paramref name="earlier"/> and <paramref name="later"/>, at most <paramref name="most"/>.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int CommonBefore(ref byte source, int earlier, int later, int most) {
        int count = 0;
#if NET8_0_OR_GREATER
        // Comparing a word leaves no loop whose end is hard to predict.
        if (earlier >= sizeof(ulong)) {
            count = System.Numerics.BitOperations.LeadingZeroCount(Load64(ref source, earlier - sizeof(ulong)) ^ Load64(ref source, later - sizeof(ulong))) >> 3;
            if (count < sizeof(ulong) || most <= sizeof(ulong)) return Math.Min(count, most);
        }
#endif
        while (count < most && Unsafe.Add(ref source, earlier - count - 1) == Unsafe.Add(ref source, later - count - 1)) count++;
        return count;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Record(ref byte source, byte[] literalBuffer, Sequence[] sequences, ref int count, ref int literals,
        int anchor, int matchStart, int distance, int length) {
        int literalLength = matchStart - anchor;
        CopyLiterals(ref source, anchor, literalBuffer, literals, literalLength);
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

    /// <summary>Copies literals 16 bytes at a time, into the spare space after them.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void CopyLiterals(ref byte source, int from, byte[] literals, int to, int length) {
        // The source keeps Slack bytes after the block and the literal buffer 16 spare bytes, so both stay in range.
        ref byte input = ref Unsafe.Add(ref source, from);
        ref byte output = ref literals[to];
        int copied = 0;
        do {
            ArchiveBuffers.Copy16(ref Unsafe.Add(ref input, copied), ref Unsafe.Add(ref output, copied));
            copied += 16;
        } while (copied < length);
    }

    // These hashes have the table's index above the tag.
    private static int TaggedShift(int tableBits) => 64 - TagBits - tableBits;
    private static uint Hash5(ulong word, int shift) => (uint)(unchecked((word << 24) * 889523592379UL) >> shift);
    private static uint Hash6(ulong word, int shift) => (uint)(unchecked((word << 16) * 227718039650203UL) >> shift);
    private static uint Hash8(ulong word, int shift) => (uint)(unchecked(word * 0xCF1BBCDCB7A56463UL) >> shift);
    private static uint ShortHash(ulong word, int shift, bool six) => six ? Hash6(word, shift) : Hash5(word, shift);

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Put(ref int table, uint hash, int position) => Unsafe.Add(ref table, (int)(hash >> TagBits)) = position << TagBits | (byte)hash;

    /// <summary>Puts a position in the table and returns the entry that was there.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static uint Replace(ref int table, uint hash, int position) {
        ref int slot = ref Unsafe.Add(ref table, (int)(hash >> TagBits));
        uint entry = (uint)slot;
        slot = position << TagBits | (byte)hash;
        return entry;
    }

    private static int Hash4(uint value, int bits) => (int)(unchecked(value * 2654435761U) >> (32 - bits));

    /// <summary>How many bytes match from <paramref name="earlier"/> and <paramref name="later"/>, stopping at <paramref name="end"/>.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int CommonLength(ref byte source, int earlier, int later, int end) {
        int start = later;
        while (later <= end - sizeof(ulong)) {
            ulong difference = Load64(ref source, earlier) ^ Load64(ref source, later);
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
        while (later < end && Unsafe.Add(ref source, earlier) == Unsafe.Add(ref source, later)) {
            earlier++;
            later++;
        }
        return later - start;
    }

    // Hashes are shifted down to the table's bit count and chain slots are masked, so every index is inside its table.
#if NET8_0_OR_GREATER
    private static ref int Slot(int[] table, int index) => ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(table), index);
#else
    private static ref int Slot(int[] table, int index) => ref table[index];
#endif

    // Callers keep every read inside _source: loads start at most a word before the block end, and Slack follows it.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static uint Load32(ref byte source, int offset) {
        uint value = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref source, offset));
        return BitConverter.IsLittleEndian ? value : BinaryPrimitives.ReverseEndianness(value);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static ulong Load64(ref byte source, int offset) {
        ulong value = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref source, offset));
        return BitConverter.IsLittleEndian ? value : BinaryPrimitives.ReverseEndianness(value);
    }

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
