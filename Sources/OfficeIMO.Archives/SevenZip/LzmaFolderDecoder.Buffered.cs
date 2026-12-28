#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
#endif
namespace OfficeIMO.Archives.SevenZip;

internal sealed partial class LzmaFolderDecoder {
    // The most bits in one symbol: a match flag, a repeat flag, ten for its length, six for the distance slot, 26 bypassed
    // and four alignment bits. Each bit takes at most one byte of input.
    private const int MaxSymbolBytes = 48;

    /// <summary>Decodes symbols for as long as the reader has any possible symbol buffered and the position is below
    /// <paramref name="stop"/>, keeping the coder's state in locals. <see cref="DecodeSymbol"/> does the rest.</summary>
    /// <returns>False after an end marker.</returns>
    private bool DecodeBufferedSymbols(LzmaRangeDecoder reader, int stop, int end) {
#if NET8_0_OR_GREATER
        // Only the careful decoder makes the strict checks.
        if (reader.StrictRange || _strictEndMarker) return true;
        reader.Prepare(MaxSymbolBytes);
        ReadOnlySpan<byte> buffered = reader.Buffered;
        nint lastStart = buffered.Length - MaxSymbolBytes, next = 0;
        if (lastStart < 0) return true;
        ref byte input = ref MemoryMarshal.GetReference(buffered);
        ref byte output = ref MemoryMarshal.GetArrayDataReference(_output);
        // Indexes below come from the same bit counts that size the models, so they stay inside them.
        ref ushort literals = ref MemoryMarshal.GetArrayDataReference(_literals);
        ref ushort matches = ref MemoryMarshal.GetArrayDataReference(_matches);
        (uint interval, uint value) = reader.State;
        int position = _position, state = _state;
        // Contexts use the low bits of the distance from the history's start, which can be negative.
        long historyStart = _historyStart;
        int bias = (int)(-historyStart & 15);
        int positionMask = _positionMask, literalPositionMask = _literalPositionMask, literalContextBits = _literalContextBits;
        uint recent = _recent[0];
        bool ended = false;
        // The helpers get copies of the coder's state: a local whose address leaves this method would live in memory, not in
        // a register.
        uint lentInterval, lentValue;
        nint lentNext;
        while (position < stop && next <= lastStart) {
            int context = (position + bias) & positionMask;
            if (LzmaRangeDecoder.Bit(ref Unsafe.Add(ref matches, state * PositionContextCount + context), ref interval, ref value, ref input, ref next) == 0) {
                int previous = position > historyStart ? Unsafe.Add(ref output, position - 1) : 0;
                int literalContext = (((position + bias) & literalPositionMask) << literalContextBits) | (previous >> (8 - literalContextBits));
                ref ushort model = ref Unsafe.Add(ref literals, literalContext * LiteralModelSize);
                int prefix = 1;
                if (state >= 7) {
                    if (recent >= _dictionarySize || recent >= position - historyStart) {
                        _position = position;
                        HistoryOffset(recent);
                    }
                    int neighbour = Unsafe.Add(ref output, position - (int)recent - 1);
                    for (int shift = 7; shift >= 0; shift--) {
                        int expected = (neighbour >> shift) & 1;
                        int bit = LzmaRangeDecoder.Bit(ref Unsafe.Add(ref model, 256 * (expected + 1) + prefix), ref interval, ref value, ref input, ref next);
                        prefix = 2 * prefix + bit;
                        if (bit != expected) break;
                    }
                }
                nint node = prefix;
                while (node < 256) LzmaRangeDecoder.StepEvenly(ref model, ref node, ref interval, ref value, ref input, ref next);
                prefix = (int)node;
                Unsafe.Add(ref output, position++) = (byte)prefix;
                state = state < 4 ? 0 : state - (state < 10 ? 3 : 6);
                continue;
            }

            int length = 1;
            ref ushort kinds = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(_repeatKinds), state * 4);
            if (LzmaRangeDecoder.Bit(ref kinds, ref interval, ref value, ref input, ref next) == 0) {
                (lentInterval, lentValue, lentNext) = (interval, value, next);
                length = _newLength.ReadBuffered(context, ref lentInterval, ref lentValue, ref input, ref lentNext);
                uint distance = ReadBufferedDistance(length - 2, ref lentInterval, ref lentValue, ref input, ref lentNext);
                (interval, value, next) = (lentInterval, lentValue, lentNext);
                if (distance == uint.MaxValue) {
                    ended = true;
                    break;
                }
                Remember(3, distance);
                recent = distance;
                state = state < 7 ? 7 : 10;
            } else {
                bool shortRepeat = LzmaRangeDecoder.Bit(ref Unsafe.Add(ref kinds, 1), ref interval, ref value, ref input, ref next) == 0;
                if (shortRepeat) {
                    shortRepeat = LzmaRangeDecoder.Bit(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(_shortRepeats), state * PositionContextCount + context),
                        ref interval, ref value, ref input, ref next) == 0;
                } else {
                    int index = LzmaRangeDecoder.Bit(ref Unsafe.Add(ref kinds, 2), ref interval, ref value, ref input, ref next) == 0 ? 1
                        : 2 + LzmaRangeDecoder.Bit(ref Unsafe.Add(ref kinds, 3), ref interval, ref value, ref input, ref next);
                    recent = _recent[index];
                    Remember(index, recent);
                }
                if (!shortRepeat) {
                    (lentInterval, lentValue, lentNext) = (interval, value, next);
                    length = _repeatLength.ReadBuffered(context, ref lentInterval, ref lentValue, ref input, ref lentNext);
                    (interval, value, next) = (lentInterval, lentValue, lentNext);
                }
                state = state < 7 ? (shortRepeat ? 9 : 8) : 11;
            }
            if (length > end - position || recent >= _dictionarySize || recent >= position - historyStart) {
                // Reports what is wrong with it.
                _position = position;
                CopyMatch(length, end);
            }
            ArchiveBuffers.CopyMatch(_output, position, (int)recent + 1, length);
            position += length;
        }
        _position = position;
        _state = state;
        reader.Advance(interval, value, (int)next);
        return !ended;
#else
        return true;
#endif
    }

#if NET8_0_OR_GREATER
    private uint ReadBufferedDistance(int length, ref uint interval, ref uint value, ref byte input, ref nint next) {
        int slot = BufferedTree(ref MemoryMarshal.GetArrayDataReference(_distanceSlots), Math.Min(3, length) * 64, 6, ref interval, ref value, ref input, ref next);
        if (slot < 4) return (uint)slot;
        int bits = slot / 2 - 1;
        uint result = (uint)(2 + slot % 2) << bits;
        ref ushort model = ref MemoryMarshal.GetArrayDataReference(_distanceAlignment);
        if (slot < 14) {
            model = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(_smallDistances), (int)result - slot);
        } else {
            uint bypassed = 0;
            for (int left = bits - 4; left > 0; left--) bypassed = bypassed << 1 | LzmaRangeDecoder.BypassBit(ref interval, ref value, ref input, ref next);
            result |= bypassed << 4;
            bits = 4;
        }
        int node = 1;
        for (int i = 0; i < bits; i++) {
            int bit = LzmaRangeDecoder.Bit(ref Unsafe.Add(ref model, node), ref interval, ref value, ref input, ref next);
            result |= (uint)bit << i;
            node = 2 * node + bit;
        }
        return result;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int BufferedTree(ref ushort model, int start, int bits, ref uint interval, ref uint value, ref byte input, ref nint next) {
        model = ref Unsafe.Add(ref model, start);
        nint node = 1;
        for (int i = 0; i < bits; i++) LzmaRangeDecoder.StepEvenly(ref model, ref node, ref interval, ref value, ref input, ref next);
        return (int)node - (1 << bits);
    }

    private sealed partial class LengthModel {
        internal int ReadBuffered(int context, ref uint interval, ref uint value, ref byte input, ref nint next) {
            ref ushort tiers = ref MemoryMarshal.GetArrayDataReference(_tiers);
            ref ushort positions = ref MemoryMarshal.GetArrayDataReference(_positions);
            if (LzmaRangeDecoder.Bit(ref tiers, ref interval, ref value, ref input, ref next) == 0)
                return 2 + BufferedTree(ref positions, context * 8, 3, ref interval, ref value, ref input, ref next);
            if (LzmaRangeDecoder.Bit(ref Unsafe.Add(ref tiers, 1), ref interval, ref value, ref input, ref next) == 0)
                return 10 + BufferedTree(ref positions, (PositionContextCount + context) * 8, 3, ref interval, ref value, ref input, ref next);
            return 18 + BufferedTree(ref MemoryMarshal.GetArrayDataReference(_long), 0, 8, ref interval, ref value, ref input, ref next);
        }
    }
#endif
}
