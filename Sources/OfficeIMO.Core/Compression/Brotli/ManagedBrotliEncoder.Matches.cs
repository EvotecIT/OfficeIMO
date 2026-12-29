using System.Buffers.Binary;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Compression;

/// <remarks>
/// Fastest and Fast take the first match from a table of earlier positions by an eight-byte hash or, after it, one by a
/// five-byte hash. Default compares the match from the first table with two from the second, and Best and Smallest search a
/// chain of earlier positions with the same five-byte hash. These weigh the length of a match against the bits its distance
/// takes, and look one position ahead before taking it. All try the last distance first, because repeating it costs few bits.
/// All probe less often the longer a run of literals gets, so data that doesn't compress costs little.
/// The tables hold places in the buffer plus one, so that zero is empty.
/// </remarks>
internal sealed partial class ManagedBrotliEncoder {
    private const int MinimumMatch = 4;
    // Whole words are loaded and copied up to the end of the content, so the buffer keeps this much room after it.
    private const int Slack = 32;

    private enum Search { None, Double, Bucket, Chain }

    private readonly Search _search;
    private readonly int _longBits, _shortBits, _skipShift, _depth, _nice, _window;
    private int[] _long = Array.Empty<int>(), _short = Array.Empty<int>();
    // For each place, modulo the window, the previous one with the same hash.
    private int[] _chain = Array.Empty<int>();
    private byte[] _source = Array.Empty<byte>();
    // Bytes of history before the next block.
    private int _end;

    /// <summary>Where the caller places the next block, after the history.</summary>
    internal ArraySegment<byte> Input {
        get {
            if (_source.Length - _end < BlockSize + Slack) MakeRoom();
            return new ArraySegment<byte>(_source, _end, BlockSize);
        }
    }

    private void AllocateTables() {
        if (_search == Search.None) return;
        _short = new int[1 << _shortBits];
        if (_search != Search.Chain) _long = new int[1 << _longBits];
        else _chain = new int[1 << WindowBits];
    }

    /// <summary>Grows the buffer to two windows, so that sliding it copies one window for each window of input.</summary>
    private void MakeRoom() {
        int needed = _end + BlockSize + Slack, complete = (2 << WindowBits) + BlockSize + Slack;
        if (needed <= complete) {
            Array.Resize(ref _source, Math.Min(complete, Math.Max(needed, 4 * _source.Length)));
            return;
        }
        // The chain slots of the places that stay only keep their meaning when these move by a multiple of the chain's size.
        int shift = (_end >> WindowBits) - 1 << WindowBits;
        Buffer.BlockCopy(_source, shift, _source, 0, _end - shift);
        _end -= shift;
        Rebase(_long, shift);
        Rebase(_short, shift);
        Rebase(_chain, shift);
    }

    private static void Rebase(int[] table, int shift) {
        for (int index = 0; index < table.Length; index++) table[index] = Math.Max(0, table[index] - shift);
    }

    /// <summary>Finds the block's commands and collects its literals.</summary>
    private int FindCommands(int start, int end, out int literals) {
        int count;
        int anchor = _search switch {
            Search.Double => FindDouble(start, end, out count, out literals),
            Search.Bucket => FindBuckets(start, end, out count, out literals),
            _ => FindChained(start, end, out count, out literals)
        };
        if (anchor < end) {
            Buffer.BlockCopy(_source, anchor, _literals, literals, end - anchor);
            literals += end - anchor;
            _commands[count++] = new Command(end - anchor, 2, 0);
        }
        return count;
    }

    private int FindDouble(int start, int end, out int count, out int literals) {
        ref byte source = ref _source[0];
        ref int longTable = ref _long[0];
        ref int shortTable = ref _short[0];
        int longShift = 64 - _longBits, shortShift = 64 - _shortBits, window = _window, skipShift = _skipShift;
        Command[] commands = _commands;
        byte[] literalBuffer = _literals;
        int found = 0, copied = 0, anchor = start, input = start, recent = _recent[0], second = _recent[1];
        // The probe for a longer match reads a word one byte further.
        int lastStart = end - sizeof(ulong) - 1;
        while (input <= lastStart) {
            int candidate, matchStart, known, attempts = 1 << skipShift;
            while (true) {
                ulong word = Load64(ref source, input);
                ref int longSlot = ref Unsafe.Add(ref longTable, Hash8(word, longShift));
                ref int shortSlot = ref Unsafe.Add(ref shortTable, Hash5(word, shortShift));
                int longCandidate = longSlot - 1, shortCandidate = shortSlot - 1;
                longSlot = shortSlot = input + 1;
                candidate = input + 1 - recent;
                if (candidate >= 0 && Load32(ref source, candidate) == (uint)(word >> 8)) {
                    matchStart = input + 1;
                    known = MinimumMatch;
                    break;
                }
                if (longCandidate >= 0 && input - longCandidate <= window && Load64(ref source, longCandidate) == word) {
                    matchStart = input;
                    candidate = longCandidate;
                    known = sizeof(ulong);
                    break;
                }
                if (shortCandidate >= 0 && input - shortCandidate <= window && Load32(ref source, shortCandidate) == (uint)word) {
                    // A long match one byte later usually beats the short one here.
                    matchStart = input + 1;
                    ulong next = Load64(ref source, matchStart);
                    ref int nextSlot = ref Unsafe.Add(ref longTable, Hash8(next, longShift));
                    candidate = nextSlot - 1;
                    nextSlot = matchStart + 1;
                    known = sizeof(ulong);
                    if (candidate < 0 || matchStart - candidate > window || Load64(ref source, candidate) != next) {
                        matchStart = input;
                        candidate = shortCandidate;
                        known = MinimumMatch;
                    }
                    break;
                }
                input += attempts++ >> skipShift;
                if (input > lastStart) goto Done;
            }

            int length = known + CommonLength(ref source, candidate + known, matchStart + known, end);
            while (matchStart > anchor && candidate > 0 && Unsafe.Add(ref source, matchStart - 1) == Unsafe.Add(ref source, candidate - 1)) {
                matchStart--;
                candidate--;
                length++;
            }
            int distance = matchStart - candidate;
            if (distance != recent) (recent, second) = (distance, recent);
            Record(ref source, literalBuffer, commands, ref found, ref copied, anchor, matchStart, length, distance);
            input = anchor = matchStart + length;
            if (input > lastStart) break;
            ulong inside = Load64(ref source, matchStart + 2);
            Unsafe.Add(ref longTable, Hash8(inside, longShift)) = matchStart + 3;
            Unsafe.Add(ref shortTable, Hash5(inside, shortShift)) = matchStart + 3;
            Unsafe.Add(ref longTable, Hash8(Load64(ref source, input - 2), longShift)) = input - 1;
            Unsafe.Add(ref shortTable, Hash5(Load64(ref source, input - 1), shortShift)) = input;
        }
            Done:
        count = found;
        literals = copied;
        return anchor;
    }

    private int FindBuckets(int start, int end, out int count, out int literals) {
        ref byte source = ref _source[0];
        int skipShift = _skipShift, nice = _nice;
        int found = 0, copied = 0, anchor = start, input = start, recent = _recent[0];
        int lastStart = end - sizeof(ulong);
        while (input <= lastStart) {
            int attempts = 1 << skipShift, length, distance, gain = 0;
            while (true) {
                length = FindInBuckets(ref source, input, end, recent, ref gain, out distance);
                if (length != 0) break;
                input += attempts++ >> skipShift;
                if (input > lastStart) goto Done;
            }
            // Look ahead while the next position can still find a better match.
            while (length < nice && input < lastStart) {
                gain += 2;
                int nextLength = FindInBuckets(ref source, input + 1, end, recent, ref gain, out int nextDistance);
                if (nextLength == 0) break;
                input++;
                length = nextLength;
                distance = nextDistance;
            }
            int indexed = input + 1;
            int matchStart = ExtendBack(ref source, input, anchor, distance);
            length += input - matchStart;
            recent = distance;
            Record(ref source, _literals, _commands, ref found, ref copied, anchor, matchStart, length, distance);
            input = anchor = matchStart + length;
            IndexBuckets(ref source, indexed, Math.Min(input, lastStart + 1));
        }
            Done:
        count = found;
        literals = copied;
        return anchor;
    }

    /// <summary>The match at <paramref name="input"/> that saves the most and more than <paramref name="gain"/>, which it updates,
    /// or 0. The place is indexed as well.</summary>
    private int FindInBuckets(ref byte source, int input, int end, int recent, ref int gain, out int distance) {
        ulong word = Load64(ref source, input);
        ref int bucket = ref Unsafe.Add(ref _short[0], Hash5(word, 65 - _shortBits) << 1);
        ref int longSlot = ref Unsafe.Add(ref _long[0], Hash8(word, 64 - _longBits));
        int first = bucket - 1, second = Unsafe.Add(ref bucket, 1) - 1, far = longSlot - 1;
        Unsafe.Add(ref bucket, 1) = bucket;
        bucket = longSlot = input + 1;
        int best = MinimumMatch - 1, limit = Math.Max(0, input - _window);
        distance = 0;
        Consider(ref source, input - recent, 0, input, end, recent, (uint)word, ref best, ref distance, ref gain);
        Consider(ref source, first, limit, input, end, recent, (uint)word, ref best, ref distance, ref gain);
        Consider(ref source, second, limit, input, end, recent, (uint)word, ref best, ref distance, ref gain);
        Consider(ref source, far, limit, input, end, recent, (uint)word, ref best, ref distance, ref gain);
        return distance == 0 ? 0 : best;
    }

    private void IndexBuckets(ref byte source, int from, int to) {
        ref int longTable = ref _long[0];
        ref int shortTable = ref _short[0];
        int longShift = 64 - _longBits, bucketShift = 65 - _shortBits;
        for (int position = from; position < to; position++) {
            ulong word = Load64(ref source, position);
            ref int bucket = ref Unsafe.Add(ref shortTable, Hash5(word, bucketShift) << 1);
            Unsafe.Add(ref bucket, 1) = bucket;
            bucket = Unsafe.Add(ref longTable, Hash8(word, longShift)) = position + 1;
        }
    }

    /// <summary>Takes a candidate from <paramref name="limit"/> on if its match is longer than <paramref name="best"/> and saves more
    /// than <paramref name="gain"/>.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Consider(ref byte source, int candidate, int limit, int input, int end, int recent, uint prefix,
        ref int best, ref int distance, ref int gain) {
        // The bytes that end one past the best length so far must match, or this candidate can't be longer.
        if (candidate < limit || Load32(ref source, candidate + best - 3) != Load32(ref source, input + best - 3) || Load32(ref source, candidate) != prefix) return;
        int length = MinimumMatch + CommonLength(ref source, candidate + MinimumMatch, input + MinimumMatch, end);
        int gained = Gain(length, input - candidate, recent);
        if (length <= best || gained <= gain) return;
        best = length;
        distance = input - candidate;
        gain = gained;
    }

    private int FindChained(int start, int end, out int count, out int literals) {
        ref byte source = ref _source[0];
        int found = 0, copied = 0, anchor = start, input = start, recent = _recent[0];
        int lastStart = end - sizeof(ulong);
        // Positions before this one are already in the chains.
        int indexed = start;
        while (input <= lastStart) {
            int attempts = 1 << _skipShift, length, distance, gain = 0;
            while (true) {
                length = FindInChain(ref source, input, end, recent, ref indexed, ref gain, out distance);
                if (length != 0) break;
                input += attempts++ >> _skipShift;
                if (input > lastStart) goto Done;
            }
            // Look ahead while the next position can still find a better match.
            while (length < _nice && input < lastStart) {
                gain += 2;
                int nextLength = FindInChain(ref source, input + 1, end, recent, ref indexed, ref gain, out int nextDistance);
                if (nextLength == 0) break;
                input++;
                length = nextLength;
                distance = nextDistance;
            }
            int matchStart = ExtendBack(ref source, input, anchor, distance);
            length += input - matchStart;
            recent = distance;
            Record(ref source, _literals, _commands, ref found, ref copied, anchor, matchStart, length, distance);
            input = anchor = matchStart + length;
        }
            Done:
        for (; indexed <= lastStart; indexed++) Insert(ref source, indexed);
        count = found;
        literals = copied;
        return anchor;
    }

    /// <summary>Where a match starts that is extended back to <paramref name="anchor"/> as far as its bytes are the same.</summary>
    private static int ExtendBack(ref byte source, int matchStart, int anchor, int distance) {
        while (matchStart > anchor && matchStart > distance &&
            Unsafe.Add(ref source, matchStart - 1) == Unsafe.Add(ref source, matchStart - 1 - distance)) matchStart--;
        return matchStart;
    }

    /// <summary>The match at <paramref name="input"/> that saves the most and more than <paramref name="gain"/>, which it updates,
    /// or 0. Every place up to there is indexed first.</summary>
    private int FindInChain(ref byte source, int input, int end, int recent, ref int indexed, ref int gain, out int distance) {
        for (; indexed < input; indexed++) Insert(ref source, indexed);
        int candidate = Insert(ref source, indexed++);
        ref int chain = ref _chain[0];
        // A slot is reused after this many positions, so only candidates inside that span have a valid link.
        int limit = Math.Max(0, input - _window), linked = input - _chain.Length, mask = _chain.Length - 1;
        int best = MinimumMatch - 1, nice = Math.Min(_nice, end - input);
        uint prefix = Load32(ref source, input);
        distance = 0;
        Consider(ref source, input - recent, 0, input, end, recent, prefix, ref best, ref distance, ref gain);
        for (int depth = _depth; candidate >= limit && depth > 0 && best < nice; depth--) {
            Consider(ref source, candidate, limit, input, end, recent, prefix, ref best, ref distance, ref gain);
            if (candidate <= linked) break;
            candidate = Unsafe.Add(ref chain, candidate & mask) - 1;
        }
        return distance == 0 ? 0 : best;
    }

    /// <summary>Roughly the bits a match saves: what its bytes would cost as literals, less what its length and distance cost.</summary>
    private static int Gain(int length, int distance, int recent) => 4 * length - (distance == recent ? 0 : Log2((uint)distance) + 3);

    private int Insert(ref byte source, int position) {
        ref int slot = ref _short[Hash5(Load64(ref source, position), 64 - _shortBits)];
        int previous = slot;
        slot = position + 1;
        _chain[position & (_chain.Length - 1)] = previous;
        return previous - 1;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Record(ref byte source, byte[] literalBuffer, Command[] commands, ref int count, ref int literals,
        int anchor, int matchStart, int length, int distance) {
        int run = matchStart - anchor;
        // Both buffers have at least 16 bytes of room after the block.
        ref byte from = ref Unsafe.Add(ref source, anchor), to = ref literalBuffer[literals];
        for (int moved = 0; moved < run; moved += 16) {
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref to, moved), Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref from, moved)));
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref to, moved + 8), Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref from, moved + 8)));
        }
        literals += run;
        commands[count++] = new Command(run, length, distance);
    }

    private static int Hash8(ulong word, int shift) => (int)(unchecked(word * 0x9E3779B97F4A7C15UL) >> shift);
    private static int Hash5(ulong word, int shift) => (int)(unchecked((word << 24) * 0x9E3779B97F4A7C15UL) >> shift);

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
                for (; (difference & 0xFF) == 0; difference >>= 8) later++;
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
}
