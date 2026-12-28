using System.Runtime.CompilerServices;
#if NET8_0_OR_GREATER
using System.Runtime.Intrinsics.X86;
#endif

namespace OfficeIMO.Archives.Compression;

internal sealed partial class ZstandardDecoder {
    // The three tables share one array: up to 512 literal length states, 512 match length states and 256 offset states.
    private const int MatchEntries = 512, OffsetEntries = 1024, SequenceEntries = 1280;

    private ulong[] _sequenceEntries = Array.Empty<ulong>();
    // The tables that the array was filled from.
    private ZstandardFseTable? _literalSource, _matchSource, _offsetSource;

    /// <summary>Executes sequences until one is damaged, might be near an end of a buffer, or is the last. That one is left
    /// untouched for the careful loop, which also reports what is wrong with it.</summary>
    /// <returns>How many sequences were executed.</returns>
    private int ExecutePlainSequences(int count, int position, int literalCount, int limit, ref int literalStateValue,
        ref int offsetStateValue, ref int matchStateValue, ref int literalValue) {
        PrepareSequenceEntries();
        // The states are places in the shared array and stay inside it: a table's baselines and bit counts only lead to its
        // own states.
        ref ulong entries = ref _sequenceEntries[0];
        nint literalState = literalStateValue, matchState = MatchEntries + matchStateValue, offsetState = OffsetEntries + offsetStateValue;
        // A word that ends at a byte starts eight before it, which here is still inside the array's memory.
        ref byte stream = ref Unsafe.Subtract(ref _block[position], sizeof(ulong));
        ref byte history = ref _history[0];
        ref byte literals = ref _literals[literalValue];
        ulong repeat0 = (uint)_repeats[0], older = (uint)_repeats[1] | (ulong)(uint)_repeats[2] << 32;
        nint unread = (nint)_bits.Remaining;
        nint literalLeft = literalCount - literalValue, target = _position;
        int sequence = 0;
        // Literals are copied up to 15 bytes past their end, which they always have room for, and matches up to 31.
        nint end = Math.Min(limit, _history.Length - Slack);
        // Before the first window of output has been produced, a match can reach back to the start of the history, which is
        // the dictionary's. After that the window counts.
        nint window = (nint)Math.Min(_window, int.MaxValue);
        nint windowEnd = (nint)Math.Max(0, Math.Min(_window - _frameProduced + target, int.MaxValue));
        while (true) {
            // A sequence takes at most 89 bits, and each load below reads 57 to 64 of them, so this many stay in the stream.
            int batch = (int)Math.Min(count - 1 - sequence, (unread - 64) / 89);
            if (batch <= 0) break;
            int left = batch;
            do {
                ulong literalEntry = Unsafe.Add(ref entries, literalState), matchEntry = Unsafe.Add(ref entries, matchState);
                ulong offsetEntry = Unsafe.Add(ref entries, offsetState);
                // The counts don't carry into each other, so one sum adds up the bits that the sequence takes. Finding every
                // value's place from it, instead of taking one after another, lets them be decoded together. Shifts and Lowest
                // only look at the low bits of a count, so the counts needn't be cut out of the entries.
                ulong sum = literalEntry + matchEntry + offsetEntry;
                nint bits = (nint)(byte)(sum + (sum >> 8));
                ulong literalBits = literalEntry >> 8, matchBits = matchEntry >> 8, offsetBits = offsetEntry >> 8;
                ulong word = WordAbove(ref stream, unread);
                nint next = unread - bits;
                ulong states = word >> (int)-bits, extra = states >> (int)sum;
                ulong offsetValue = offsetEntry >> 32;
                if (bits <= 57) {
                    offsetValue += Lowest(extra >> (int)(literalBits + matchBits), offsetBits);
                } else {
                    // One load gives at least 57 bits, so these are three.
                    offsetValue += Lowest(word >> -(int)offsetBits, offsetBits);
                    int stateBits = (byte)sum, lengthBits = (byte)(literalBits + matchBits);
                    extra = WordAbove(ref stream, next + stateBits + lengthBits) >> -lengthBits;
                    states = WordAbove(ref stream, next + stateBits) >> -stateBits;
                }
                nint literalLength = (nint)((literalEntry >> 32) + Lowest(extra, literalBits));
                nint matchLength = (nint)((matchEntry >> 32) + Lowest(extra >> (int)literalBits, matchBits));

                // Values above 3 are new offsets. The others repeat one of the last three, or one less than the last.
                ulong distance = offsetValue - 3, olderNext = older << 32 | repeat0;
                if (offsetValue <= 3) {
                    if (literalLength != 0) offsetValue--;
                    if (offsetValue == 0) {
                        distance = repeat0;
                        olderNext = older;
                    } else if (offsetValue == 1) {
                        distance = (uint)older;
                        olderNext = older >> 32 << 32 | repeat0;
                    } else {
                        distance = offsetValue == 2 ? older >> 32 : repeat0 - 1;
                    }
                }
                nint matchStart = target + literalLength;
                nint reach = matchStart <= windowEnd ? matchStart : window;
                if (literalLength > literalLeft || matchLength > end - matchStart || distance - 1 >= (ulong)reach) goto Refused;
                older = olderNext;
                repeat0 = distance;
                // The states come before the copies, so that a wrongly predicted length doesn't hold up the next sequence.
                literalState = (nint)((ushort)(literalEntry >> 16) + Lowest(states >> (int)(matchEntry + offsetEntry), literalEntry));
                matchState = (nint)((ushort)(matchEntry >> 16) + Lowest(states >> (int)offsetEntry, matchEntry));
                offsetState = (nint)((ushort)(offsetEntry >> 16) + Lowest(states, offsetEntry));
                unread = next;

                ref byte output = ref Unsafe.Add(ref history, target);
                ArchiveBuffers.Copy16(ref literals, ref output);
                if (literalLength > 16) {
                    for (nint copied = 16; copied < literalLength; copied += 16)
                        ArchiveBuffers.Copy16(ref Unsafe.Add(ref literals, copied), ref Unsafe.Add(ref output, copied));
                }
                literals = ref Unsafe.Add(ref literals, literalLength);
                literalLeft -= literalLength;
                target = matchStart + matchLength;
                if (distance >= 16) {
                    output = ref Unsafe.Add(ref history, matchStart);
                    ref byte input = ref Unsafe.Subtract(ref output, (nint)distance);
                    // Few matches are longer than 32 bytes, while whether they pass 16 is hard to predict.
                    ArchiveBuffers.Copy16(ref input, ref output);
                    ArchiveBuffers.Copy16(ref Unsafe.Add(ref input, 16), ref Unsafe.Add(ref output, 16));
                    for (nint copied = 32; copied < matchLength; copied += 16)
                        ArchiveBuffers.Copy16(ref Unsafe.Add(ref input, copied), ref Unsafe.Add(ref output, copied));
                } else {
                    ArchiveBuffers.CopyMatch(_history, (int)matchStart, (int)distance, (int)matchLength);
                }
            } while (--left > 0);
            sequence += batch;
            continue;
        Refused:
            sequence += batch - left;
            break;
        }
        _repeats[0] = (int)repeat0;
        _repeats[1] = (int)older;
        _repeats[2] = (int)(older >> 32);
        _bits.Remaining = unread;
        _position = (int)target;
        literalStateValue = (int)literalState;
        offsetStateValue = (int)offsetState - OffsetEntries;
        matchStateValue = (int)matchState - MatchEntries;
        literalValue = literalCount - (int)literalLeft;
        return sequence;
    }

    private void PrepareSequenceEntries() {
        if (_sequenceEntries.Length == 0) _sequenceEntries = System.Buffers.ArrayPool<ulong>.Shared.Rent(SequenceEntries);
        if (_literalSource != _literalLengths) {
            _literalSource = _literalLengths!;
            _literalSource.WriteSequenceEntries(_sequenceEntries, 0, ZstandardSequenceTables.LiteralLengthBaselines, ZstandardSequenceTables.LiteralLengthExtraBits);
        }
        if (_matchSource != _matchLengths) {
            _matchSource = _matchLengths!;
            _matchSource.WriteSequenceEntries(_sequenceEntries, MatchEntries, ZstandardSequenceTables.MatchLengthBaselines, ZstandardSequenceTables.MatchLengthExtraBits);
        }
        if (_offsetSource != _offsets) {
            _offsetSource = _offsets!;
            _offsetSource.WriteSequenceEntries(_sequenceEntries, OffsetEntries, ZstandardSequenceTables.OffsetBaselines, ZstandardSequenceTables.OffsetExtraBits);
        }
    }

    private void ReleaseSequenceEntries() {
        ulong[] entries = _sequenceEntries;
        _sequenceEntries = Array.Empty<ulong>();
        _literalSource = _matchSource = _offsetSource = null;
        if (entries.Length > 0) System.Buffers.ArrayPool<ulong>.Shared.Return(entries);
    }

    /// <summary>The highest of a stream's <paramref name="unread"/> bits, at least 57 of them, from the top of the word down.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static ulong WordBelow(ref byte stream, int unread) {
        ulong word = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref stream, ((unread + 7) >> 3) - 8));
        return (BitConverter.IsLittleEndian ? word : System.Buffers.Binary.BinaryPrimitives.ReverseEndianness(word)) << (-unread & 7);
    }

    /// <summary>The same for a <paramref name="stream"/> that starts eight bytes earlier.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static ulong WordAbove(ref byte stream, nint unread) {
        ulong word = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref stream, (unread + 7) >> 3));
        return (BitConverter.IsLittleEndian ? word : System.Buffers.Binary.BinaryPrimitives.ReverseEndianness(word)) << ((int)-unread & 7);
    }

    /// <summary>The lowest bits of a word: as many as the low byte of <paramref name="count"/> says, up to 63.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static ulong Lowest(ulong word, ulong count) =>
#if NET8_0_OR_GREATER
        Bmi2.X64.IsSupported ? Bmi2.X64.ZeroHighBits(word, count) :
#endif
        word & ((1UL << (int)count) - 1);
}
