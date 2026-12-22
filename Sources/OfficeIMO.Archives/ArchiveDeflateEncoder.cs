using System.Buffers.Binary;
#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
#endif

namespace OfficeIMO.Archives;

/// <summary>Raw Deflate (RFC 1951) encoder whose output depends only on the input bytes.</summary>
/// <remarks>The runtime DeflateStream links whichever zlib the platform ships, so its bytes differ between .NET
/// versions and operating systems. This encoder uses deterministic search settings and pure managed arithmetic: hash chains,
/// searched greedily at Fastest and Fast and with lazy matching above, long runs without matches searched less often,
/// and for every block the smallest of dynamic Huffman, fixed Huffman and stored encodings.
/// The result is identical for every target framework, platform and write chunking.</remarks>
internal sealed partial class ArchiveDeflateEncoder {
    private const int WindowSize = 32768;
    private const int WindowMask = WindowSize - 1;
    private const int HashBits = 15;
    private const int HashSize = 1 << HashBits;
    private const int MinMatch = 3;
    private const int MaxMatch = 258;
    private const int MinLookahead = MaxMatch + MinMatch + 1;
    private const int MaxDistance = WindowSize - MinLookahead;
    private const int TooFar = 4096;
    private const int Span = 8 * WindowSize;
    private const int SkipAfter = 64;
    private const int SkipShift = 4;
    private const int SymbolCapacity = 16384;
    private const int RawCapacity = 256 * 1024;

    private static readonly int[] LengthBases = {
        3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258
    };
    private static readonly int[] LengthExtraBits = {
        0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0
    };
    private static readonly int[] DistanceBases = {
        1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073,
        4097, 6145, 8193, 12289, 16385, 24577
    };
    private static readonly int[] DistanceExtraBits = {
        0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13
    };
    private static readonly int[] CodeLengthOrder = { 16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15 };
    private static readonly byte[] LengthCodes = CreateLengthCodes();
    private static readonly byte[] DistanceCodes = CreateDistanceCodes();
    private static readonly byte[] FixedLiteralLengths = CreateFixedLiteralLengths();
    private static readonly byte[] FixedDistanceLengths = Enumerable.Repeat((byte)5, 30).ToArray();

    private static readonly ushort[] FixedLiteralCodes = Codes(FixedLiteralLengths, new ushort[FixedLiteralLengths.Length]);
    private static readonly ushort[] FixedDistanceCodes = Codes(FixedDistanceLengths, new ushort[FixedDistanceLengths.Length]);

    private Stream _destination;
    private readonly (int Chain, int Good, int Nice, int Lazy, int SplitIntervals) _effort;
    // The window keeps WindowSize bytes of history ahead of a Span-byte input area, so the tables are rebased once per Span.
    private byte[] _window = Array.Empty<byte>();
    private readonly int[] _head = new int[HashSize];
    private readonly int[] _previous = new int[WindowSize];
    private readonly ushort[] _symbolLengths = new ushort[SymbolCapacity];
    private readonly ushort[] _symbolDistances = new ushort[SymbolCapacity];
    private byte[] _raw = Array.Empty<byte>();
    private readonly int[] _literalFrequencies = new int[286];
    private readonly int[] _distanceFrequencies = new int[30];
    private readonly byte[] _output = new byte[64 * 1024];
    private int _outputCount;
    private ulong _bits;
    private int _bitCount;
    private int _symbols;
    // Bytes the current block covers. They stay in the window from _blockStart on, except the first _rawSaved, which
    // a slide moved into _raw. Stored blocks read the remainder directly from the window.
    private int _rawCount;
    private int _rawSaved;
    private int _blockStart = 1;
    private int _start;
    private int _lookahead;
    private int _matchLength = MinMatch - 1;
    private int _matchStart;
    private int _previousMatch;
    private bool _matchAvailable;
    // Positions in a row that found no match; long runs are emitted with fewer searches.
    private int _literalRun;
    private bool _finished;
    // The plan and codes of the current block, refilled for each block.
    private readonly BlockPlan _plan = new();
    private BlockPlan[,]? _partitionPlans;
    private readonly ushort[] _literalCodes = new ushort[LiteralAlphabet];
    private readonly ushort[] _distanceCodes = new ushort[DistanceAlphabet];
    private readonly ushort[] _codeLengthCodes = new ushort[CodeLengthAlphabet];

    internal ArchiveDeflateEncoder(Stream destination, ArchiveCompressionLevel level = ArchiveCompressionLevel.Default) {
        _destination = destination;
        _effort = ArchiveCompressionLevels.Validate(level) switch {
            ArchiveCompressionLevel.Fastest => (1, 4, 16, 0, 1),
            ArchiveCompressionLevel.Fast => (4, 16, 64, 0, 1),
            ArchiveCompressionLevel.Best => (64, 16, 128, 32, 4),
            ArchiveCompressionLevel.Smallest => (1024, 40, 258, 96, 8),
            _ => (16, 8, 128, 16, 1)
        };
        // Position 0 doubles as "no match"; the first window byte is still emitted, it just never starts a match.
        _start = 1;
    }

    internal void Write(byte[] buffer, int offset, int count) {
        if (_finished) throw new InvalidOperationException("The Deflate stream is already finished.");
        while (count > 0) {
            if (_start + _lookahead >= Span + WindowSize) Slide();
            int space = Span + WindowSize - (_start + _lookahead);
            int chunk = Math.Min(space, count);
            // Reserve lookahead even for a short final write. Once the input outgrows
            // two history windows, allocate the full slide area only once.
            int needed = _start + _lookahead + chunk + MaxMatch;
            if (needed > _window.Length) {
                int capacity = Math.Max(needed, Math.Max(4096, _window.Length * 2));
                if (capacity > 2 * WindowSize + MaxMatch + 1) capacity = Span + WindowSize + MaxMatch;
                Array.Resize(ref _window, capacity);
            }
            Buffer.BlockCopy(buffer, offset, _window, _start + _lookahead, chunk);
            _lookahead += chunk; offset += chunk; count -= chunk;
            Process(final: false);
        }
    }

    /// <summary>Encodes everything remaining as the final block and pads the last byte.</summary>
    internal void Finish() {
        if (_finished) return;
        _finished = true;
        Process(final: true);
        if (_matchAvailable) { AddLiteral(_window[_start - 1]); _matchAvailable = false; }
        FlushBlock(final: true);
        if (_bitCount > 0) { _output[_outputCount++] = (byte)_bits; _bits = 0; _bitCount = 0; }
        DrainOutput();
    }

    /// <summary>Starts another independent Deflate stream on the same destination, reusing the encoder buffers.</summary>
    internal void Restart() => Restart(_destination);

    /// <summary>Starts another independent Deflate stream, reusing the encoder buffers. Its bytes are the ones a new
    /// encoder would write.</summary>
    internal void Restart(Stream destination) {
        if (!_finished) throw new InvalidOperationException("Finish the Deflate stream before restarting the encoder.");
        _destination = destination;
        // Starting a full match distance past the last stream puts every position it indexed out of reach, so the tables
        // are cleared only when the window has no room left for that. A chain is entered through the heads alone.
        _start += MaxDistance;
        if (_start >= Span) {
            Array.Clear(_head, 0, _head.Length);
            _start = 1;
        }
        _lookahead = 0;
        _matchLength = MinMatch - 1;
        _matchStart = 0;
        _previousMatch = 0;
        _matchAvailable = false;
        _literalRun = 0;
        _blockStart = _start;
        _finished = false;
    }

    private void Process(bool final) {
        if (_effort.Lazy == 0) {
            ProcessGreedy(final);
            return;
        }
        byte[] window = _window;
        int start = _start, lookahead = _lookahead;
        int matchLength = _matchLength, matchStart = _matchStart, previousMatch = _previousMatch;
        bool available = _matchAvailable;
        int lazy = _effort.Lazy;
        int run = _literalRun;
        while (lookahead >= MinLookahead || final && lookahead > 0) {
            if (start >= Span + MaxDistance) {
                _start = start; _matchStart = matchStart; _previousMatch = previousMatch;
                Slide();
                start = _start; matchStart = _matchStart; previousMatch = _previousMatch;
            }
            int hashHead = lookahead >= HashBytes ? Insert(window, start) : 0;
            int previousLength = matchLength;
            previousMatch = matchStart;
            matchLength = MinMatch - 1;
            // Shorter than MaxDistance, like the rest of the chain: a slide forgets positions exactly that far back.
            if (hashHead != 0 && previousLength < lazy && start - hashHead < MaxDistance) {
                matchLength = LongestMatch(hashHead, start, lookahead, previousLength, ref matchStart);
                if (matchLength == MinMatch && start - matchStart > TooFar) matchLength = MinMatch - 1;
            }
            if (previousLength >= MinMatch && matchLength <= previousLength) {
                int maxInsert = start + lookahead - HashBytes;
                AddMatch(start - 1 - previousMatch, previousLength, start - 1);
                lookahead -= previousLength - 1;
                int remaining = previousLength - 2;
                do { if (++start <= maxInsert) Insert(window, start); } while (--remaining != 0);
                available = false; matchLength = MinMatch - 1; start++;
                run = 0;
            } else if (available) {
                AddLiteral(window[start - 1]);
                start++; lookahead--;
                if (matchLength < MinMatch && ++run >= SkipAfter) {
                    // A long run without matches: emit the next bytes as literals without searching them.
                    // The cap keeps the skip within the lookahead every non-final pass has, so where the caller's
                    // writes end does not change the output.
                    int skip = Math.Min(Math.Min(1 + ((run - SkipAfter) >> SkipShift), MinLookahead - 1), lookahead);
                    AddLiterals(window, start - 1, skip);
                    start += skip - 1; lookahead -= skip - 1;
                    available = false;
                }
            } else {
                available = true; start++; lookahead--;
            }
        }
        _start = start; _lookahead = lookahead;
        _matchLength = matchLength; _matchStart = matchStart; _previousMatch = previousMatch;
        _matchAvailable = available;
        _literalRun = run;
    }

    /// <summary>Takes the longest match at each position without looking one byte ahead (Fastest and Fast).</summary>
    private void ProcessGreedy(bool final) {
        byte[] window = _window;
        int start = _start, lookahead = _lookahead;
        int run = _literalRun;
        int insertLimit = _effort.Good;
        int chain = _effort.Chain;
        int nice = _effort.Nice;
        while (lookahead >= MinLookahead || final && lookahead > 0) {
            if (start >= Span + MaxDistance) {
                _start = start;
                Slide();
                start = _start;
            }
            int length = 0, matchStart = 0;
            if (lookahead >= HashBytes) {
                int head = Insert(window, start);
                if (head != 0 && start - head < MaxDistance) {
                    // The newest candidate is checked here; only a short match walks the rest of the chain.
                    int maximum = Math.Min(MaxMatch, lookahead);
                    if (Load32(window, head) == Load32(window, start)) {
                        length = Math.Min(maximum, 4 + MatchLength(window, head + 4, start + 4, maximum - 4));
                        matchStart = head;
                    }
                    if (length < nice && chain > 1) {
                        int next = Chain(_previous, head & WindowMask);
                        if (next > (start > MaxDistance ? start - MaxDistance : 0))
                            length = LongestMatch(next, start, lookahead, Math.Max(length, MinMatch - 1), ref matchStart, chain - 1);
                        if (length == MinMatch && start - matchStart > TooFar) length = 0;
                    }
                }
            }
            if (length >= MinMatch) {
                AddMatch(start - matchStart, length, start);
                int maxInsert = start + lookahead - HashBytes;
                // Short matches index every covered position; long ones only their end, which is where a following match starts.
                int from = length <= insertLimit ? start + 1 : start + length - 1;
                for (int position = from; position < start + length && position <= maxInsert; position++) Insert(window, position);
                start += length; lookahead -= length;
                run = 0;
                continue;
            }
            if (++run < SkipAfter) {
                AddLiteral(window[start]);
                start++; lookahead--;
                continue;
            }
            // Capped as in the lazy parser, so the output does not depend on where the caller's writes end.
            int literals = Math.Min(Math.Min(1 + ((run - SkipAfter) >> SkipShift), MinLookahead - 1), lookahead);
            AddLiterals(window, start, literals);
            start += literals; lookahead -= literals;
        }
        _start = start; _lookahead = lookahead;
        _literalRun = run;
    }

    // Positions are hashed on four bytes: a three-byte match rarely pays for itself and the longer key keeps chains short.
    private const int HashBytes = 4;

    private int Insert(byte[] window, int position) {
        int hash = (int)(unchecked(Load32(window, position) * 2654435761U) >> (32 - HashBits));
        int head = _head[hash];
        _previous[position & WindowMask] = head;
        _head[hash] = position;
        return head;
    }

    private int LongestMatch(int current, int scan, int lookahead, int previousLength, ref int matchStart) =>
        LongestMatch(current, scan, lookahead, previousLength, ref matchStart, _effort.Chain);

    private int LongestMatch(int current, int scan, int lookahead, int previousLength, ref int matchStart, int chain) {
        int best = previousLength;
        int nice = Math.Min(_effort.Nice, lookahead);
        int limit = scan > MaxDistance ? scan - MaxDistance : 0;
        int maximum = Math.Min(MaxMatch, lookahead);
        if (previousLength >= _effort.Good) chain = Math.Max(1, chain >> 2);
        byte[] window = _window;
        int[] previous = _previous;
        if (best >= maximum) return Math.Min(best, lookahead);
        // A candidate can only be longer if it agrees at the current best length, so check those bytes first.
        ushort scanEnd = Load16(window, scan + best - 1);
        ushort scanStart = Load16(window, scan);
        do {
            int match = current;
            if (Load16(window, match + best - 1) != scanEnd || Load16(window, match) != scanStart) continue;
            int length = 2 + MatchLength(window, match + 2, scan + 2, maximum - 2);
            if (length > best) {
                matchStart = current;
                best = length;
                if (length >= nice || length >= maximum) break;
                scanEnd = Load16(window, scan + best - 1);
            }
        } while ((current = Chain(previous, current & WindowMask)) > limit && --chain != 0);
        return Math.Min(best, lookahead);
    }

    /// <summary>How many bytes agree from <paramref name="earlier"/> and <paramref name="later"/>, up to <paramref name="maximum"/>.</summary>
    private static int MatchLength(byte[] window, int earlier, int later, int maximum) {
        int length = 0;
        while (length <= maximum - sizeof(ulong)) {
            ulong difference = Load64(window, earlier + length) ^ Load64(window, later + length);
            if (difference != 0) {
#if NET8_0_OR_GREATER
                return length + (System.Numerics.BitOperations.TrailingZeroCount(difference) >> 3);
#else
                while ((difference & 0xFF) == 0) { difference >>= 8; length++; }
                return length;
#endif
            }
            length += sizeof(ulong);
        }
        while (length < maximum && window[earlier + length] == window[later + length]) length++;
        return length;
    }

#if NET8_0_OR_GREATER
    // The window keeps MaxMatch bytes of slack past the data, and every read stays below scan + MaxMatch.
    private static uint Load32(byte[] window, int offset) {
        uint value = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(window), offset));
        return BitConverter.IsLittleEndian ? value : BinaryPrimitives.ReverseEndianness(value);
    }

    private static ushort Load16(byte[] window, int offset) =>
        Unsafe.ReadUnaligned<ushort>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(window), offset));

    private static ulong Load64(byte[] window, int offset) {
        ulong value = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(window), offset));
        return BitConverter.IsLittleEndian ? value : BinaryPrimitives.ReverseEndianness(value);
    }

    private static int Chain(int[] previous, int index) => Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(previous), index);
#else
    private static uint Load32(byte[] window, int offset) => BinaryPrimitives.ReadUInt32LittleEndian(window.AsSpan(offset, sizeof(uint)));
    private static ushort Load16(byte[] window, int offset) => BinaryPrimitives.ReadUInt16LittleEndian(window.AsSpan(offset, sizeof(ushort)));
    private static ulong Load64(byte[] window, int offset) => BinaryPrimitives.ReadUInt64LittleEndian(window.AsSpan(offset, sizeof(ulong)));
    private static int Chain(int[] previous, int index) => previous[index];
#endif

    private void Slide() {
        // Every byte before the slide point is already part of a block; keep the current block's share of them.
        int keep = Span - _blockStart;
        if (keep > 0) {
            int needed = _rawSaved + keep;
            if (needed > _raw.Length)
                Array.Resize(ref _raw, Math.Min(RawCapacity + MaxMatch, Math.Max(needed, _raw.Length * 2)));
            Buffer.BlockCopy(_window, _blockStart, _raw, _rawSaved, keep);
            _rawSaved += keep;
            _blockStart = Span;
        }
        _blockStart -= Span;
        Buffer.BlockCopy(_window, Span, _window, 0, WindowSize + MaxMatch);
        _start -= Span; _matchStart -= Span; _previousMatch -= Span;
        Rebase(_head);
        Rebase(_previous);
    }

    private static void Rebase(int[] table) {
        for (int index = 0; index < table.Length; index++) {
            int value = table[index] - Span;
            table[index] = value > 0 ? value : 0;
        }
    }

    private void AddLiteral(byte value) {
        _symbolLengths[_symbols] = value; _symbolDistances[_symbols] = 0; _symbols++;
        _literalFrequencies[value]++;
        _rawCount++;
        if (_symbols == SymbolCapacity || _rawCount >= RawCapacity) FlushBlock(final: false);
    }

    private void AddLiterals(byte[] window, int position, int count) {
        while (count > 0) {
            int take = Math.Min(count, Math.Min(SymbolCapacity - _symbols, RawCapacity - _rawCount));
            ushort[] lengths = _symbolLengths, distances = _symbolDistances;
            int[] frequencies = _literalFrequencies;
            int symbols = _symbols;
            for (int index = 0; index < take; index++) {
                byte value = window[position + index];
                lengths[symbols + index] = value;
                distances[symbols + index] = 0;
                frequencies[value]++;
            }
            _symbols = symbols + take;
            _rawCount += take;
            position += take;
            count -= take;
            if (_symbols == SymbolCapacity || _rawCount >= RawCapacity) FlushBlock(final: false);
        }
    }

    private void AddMatch(int distance, int length, int position) {
        _symbolLengths[_symbols] = (ushort)length; _symbolDistances[_symbols] = (ushort)distance; _symbols++;
        _literalFrequencies[257 + LengthCodes[length]]++;
        _distanceFrequencies[DistanceCodes[distance - 1]]++;
        _rawCount += length;
        if (_symbols == SymbolCapacity || _rawCount >= RawCapacity) FlushBlock(final: false);
    }

    private static long StoredBits(int rawCount, int bitPosition) {
        long bits = 0;
        int remaining = rawCount;
        do {
            int chunk = Math.Min(remaining, 65535);
            bits += 3 + (8 - (bitPosition + 3) % 8) % 8 + 32 + 8L * chunk;
            bitPosition = 0; remaining -= chunk;
        } while (remaining > 0);
        return bits;
    }

    private void WriteStored(bool final, int start, int count) {
        int offset = start;
        int end = start + count;
        do {
            int chunk = Math.Min(end - offset, 65535);
            bool last = offset + chunk == end;
            WriteBits(final && last ? 1 : 0, 1); WriteBits(0, 2);
            if (_bitCount > 0) WriteBits(0, 8 - _bitCount % 8 == 8 ? 0 : 8 - _bitCount % 8);
            WriteBits(chunk, 16); WriteBits(~chunk & 0xffff, 16);
            FlushBitBytes();
            DrainOutput();
            int saved = Math.Min(chunk, Math.Max(0, _rawSaved - offset));
            if (saved != 0) _destination.Write(_raw, offset, saved);
            if (chunk > saved) _destination.Write(_window, _blockStart + offset + saved - _rawSaved, chunk - saved);
            offset += chunk;
        } while (offset < end);
    }

    private void WriteData(ushort[] literalCodes, byte[] literalLengths, ushort[] distanceCodes, byte[] distanceLengths, int start, int end) {
        // The bit buffer stays in registers: each field adds at most 28 bits to fewer than 32 pending ones, and whole
        // 32-bit words are stored as soon as they fill.
        ulong bits = _bits;
        int bitCount = _bitCount;
        byte[] output = _output;
        int count = _outputCount;
        ushort[] symbolLengths = _symbolLengths, symbolDistances = _symbolDistances;
        for (int index = start; index < end; index++) {
            if (count > output.Length - 16) {
                _bits = bits; _bitCount = bitCount; _outputCount = count;
                DrainOutput();
                bits = _bits; bitCount = _bitCount; count = _outputCount;
            }
            int distance = symbolDistances[index];
            int value = symbolLengths[index];
            if (distance == 0) {
                bits |= (ulong)literalCodes[value] << bitCount;
                bitCount += literalLengths[value];
            } else {
                int lengthCode = LengthCodes[value];
                bits |= (ulong)literalCodes[257 + lengthCode] << bitCount;
                bitCount += literalLengths[257 + lengthCode];
                bits |= (ulong)(uint)(value - LengthBases[lengthCode]) << bitCount;
                bitCount += LengthExtraBits[lengthCode];
                if (bitCount >= 32) {
                    BinaryPrimitives.WriteUInt32LittleEndian(output.AsSpan(count, sizeof(uint)), (uint)bits);
                    count += 4; bits >>= 32; bitCount -= 32;
                }
                int distanceCode = DistanceCodes[distance - 1];
                bits |= (ulong)distanceCodes[distanceCode] << bitCount;
                bitCount += distanceLengths[distanceCode];
                bits |= (ulong)(uint)(distance - DistanceBases[distanceCode]) << bitCount;
                bitCount += DistanceExtraBits[distanceCode];
            }
            if (bitCount >= 32) {
                BinaryPrimitives.WriteUInt32LittleEndian(output.AsSpan(count, sizeof(uint)), (uint)bits);
                count += 4; bits >>= 32; bitCount -= 32;
            }
        }
        _bits = bits; _bitCount = bitCount; _outputCount = count;
        WriteBits(literalCodes[256], literalLengths[256]);
    }

    /// <summary>Appends the run-length coded lengths to <paramref name="runs"/> and returns how many entries it then holds.</summary>
    private static int AppendCodeLengthRuns(byte[] lengths, int count, int[] runs, int runCount) {
        int index = 0;
        while (index < count) {
            int value = lengths[index];
            int run = 1;
            while (index + run < count && lengths[index + run] == value) run++;
            if (value == 0 && run >= 3) {
                int remaining = run;
                while (remaining >= 3) {
                    if (remaining >= 11) { int take = Math.Min(remaining, 138); runs[runCount++] = 18 | (take - 11) << 8; remaining -= take; }
                    else { runs[runCount++] = 17 | (remaining - 3) << 8; remaining = 0; }
                }
                for (int left = 0; left < remaining; left++) runs[runCount++] = 0;
            } else if (value != 0 && run >= 4) {
                runs[runCount++] = value;
                int remaining = run - 1;
                while (remaining >= 3) { int take = Math.Min(remaining, 6); runs[runCount++] = 16 | (take - 3) << 8; remaining -= take; }
                for (int left = 0; left < remaining; left++) runs[runCount++] = value;
            } else {
                for (int left = 0; left < run; left++) runs[runCount++] = value;
            }
            index += run;
        }
        return runCount;
    }

    /// <summary>Fills <paramref name="codes"/> with the bit-reversed canonical codes of these lengths and returns it.</summary>
    private static ushort[] Codes(byte[] lengths, ushort[] codes) {
        Span<int> counts = stackalloc int[16];
        counts.Clear();
        foreach (byte length in lengths) counts[length]++;
        counts[0] = 0;
        Span<int> next = stackalloc int[16];
        next.Clear();
        int code = 0;
        for (int bits = 1; bits < 16; bits++) { code = (code + counts[bits - 1]) << 1; next[bits] = code; }
        for (int symbol = 0; symbol < lengths.Length; symbol++) {
            int length = lengths[symbol];
            if (length == 0) { codes[symbol] = 0; continue; }
            int value = next[length]++;
            int reversed = 0;
            for (int bit = 0; bit < length; bit++) { reversed = (reversed << 1) | (value & 1); value >>= 1; }
            codes[symbol] = (ushort)reversed;
        }
        return codes;
    }

    private void WriteBits(int value, int count) {
        if (count == 0) return;
        _bits |= (ulong)(uint)value << _bitCount;
        _bitCount += count;
        if (_bitCount >= 32) FlushBitBytes();
    }

    private void FlushBitBytes() {
        while (_bitCount >= 8) {
            if (_outputCount == _output.Length) DrainOutput();
            _output[_outputCount++] = (byte)_bits;
            _bits >>= 8; _bitCount -= 8;
        }
    }

    private void DrainOutput() {
        FlushBitBytes();
        if (_outputCount == 0) return;
        _destination.Write(_output, 0, _outputCount);
        _outputCount = 0;
    }

    private static byte[] CreateLengthCodes() {
        var codes = new byte[MaxMatch + 1];
        for (int code = 0; code < LengthBases.Length; code++) {
            int end = code + 1 < LengthBases.Length ? LengthBases[code + 1] : MaxMatch + 1;
            for (int length = LengthBases[code]; length < end; length++) codes[length] = (byte)code;
        }
        codes[MaxMatch] = 28;
        return codes;
    }

    private static byte[] CreateDistanceCodes() {
        var codes = new byte[WindowSize];
        for (int code = 0; code < DistanceBases.Length; code++) {
            int end = code + 1 < DistanceBases.Length ? DistanceBases[code + 1] : WindowSize + 1;
            for (int distance = DistanceBases[code]; distance < end; distance++) codes[distance - 1] = (byte)code;
        }
        return codes;
    }

    private static byte[] CreateFixedLiteralLengths() {
        var lengths = new byte[288];
        for (int symbol = 0; symbol < 288; symbol++) lengths[symbol] = (byte)(symbol < 144 ? 8 : symbol < 256 ? 9 : symbol < 280 ? 7 : 8);
        // All 288 lengths take part in the canonical code assignment, although symbols 286 and 287 never occur.
        return lengths;
    }
}
