using System.Runtime.CompilerServices;
#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
#endif

namespace OfficeIMO.Archives.Compression;

/// <remarks>
/// The sequence writer flushes whole bytes after each group of state transitions and retains up to seven bits.
/// The literal writer does so after every five codes. An oversized payload makes the block go raw.
/// </remarks>
internal sealed partial class ZstandardBlockEncoder {
    /// <summary>Writes the sequences backwards with their FSE states, then the final states and the end marker.</summary>
    private int WriteSequences(int count, SequenceStates literalStates, SequenceStates offsetStates, SequenceStates matchStates, int cursor) {
        byte[] payload = _payload;
        int limit = payload.Length - sizeof(uint);
        ulong bits = 0;
        int pending = 0;
        var literals = new StateCoder(literalStates);
        var offsets = new StateCoder(offsetStates);
        var matches = new StateCoder(matchStates);
        Sequence[] sequences = _sequences;
        byte[] literalCodes = _literalCodes, matchCodes = _matchCodes, offsetCodes = _offsetCodes;
        // Per code: its baseline in the low bits and its extra-bit count in the top byte.
        int[] literalExtra = LiteralLengthExtras;
        int[] matchExtra = MatchLengthExtras;

        int index = count - 1;
        int literalState = literals.Start(literalCodes[index]);
        int offsetState = offsets.Start(offsetCodes[index]);
        int matchState = matches.Start(matchCodes[index]);
        while (true) {
            Sequence sequence = sequences[index];
            int literalExtraBits = literalExtra[literalCodes[index]];
            int matchExtraBits = matchExtra[matchCodes[index]];
            int offsetCode = offsetCodes[index];
            // Extra bits in reverse reading order: literal length, match length, then offset.
            bits |= (ulong)(uint)(sequence.Literals - (literalExtraBits & 0xFFFFFF)) << pending;
            pending += literalExtraBits >> 24;
            bits |= (ulong)(uint)(sequence.Length - (matchExtraBits & 0xFFFFFF)) << pending;
            pending += matchExtraBits >> 24;
            bits |= (ulong)(uint)(sequence.Offset - (1 << offsetCode)) << pending;
            pending += offsetCode;
            // At most 7 carried bits, 16+16 length bits and 24 offset bits. Whether the state transitions (8+9+9 bits) still
            // fit after them is hard to predict, so the whole bytes are always stored first.
            if (cursor > payload.Length - 2 * sizeof(ulong)) return payload.Length;
            StoreBytes(payload, ref cursor, ref bits, ref pending);
            if (--index < 0) break;

            // The states that lead here from the previous sequence, with the bits the reader uses to move.
            offsetState = offsets.Precede(offsetCodes[index], offsetState, ref bits, ref pending);
            matchState = matches.Precede(matchCodes[index], matchState, ref bits, ref pending);
            literalState = literals.Precede(literalCodes[index], literalState, ref bits, ref pending);
            StoreBytes(payload, ref cursor, ref bits, ref pending);
        }
        bits |= (ulong)(uint)matchState << pending;
        pending += matchStates.AccuracyLog;
        bits |= (ulong)(uint)offsetState << pending;
        pending += offsetStates.AccuracyLog;
        if (pending >= 32) Store(payload, limit, ref cursor, ref bits, ref pending);
        bits |= (ulong)(uint)literalState << pending;
        pending += literalStates.AccuracyLog;
        return Finish(payload, limit, cursor, bits, pending);
    }

    private static readonly int[] LiteralLengthExtras = Extras(ZstandardSequenceTables.LiteralLengthBaselines, ZstandardSequenceTables.LiteralLengthExtraBits);
    private static readonly int[] MatchLengthExtras = Extras(ZstandardSequenceTables.MatchLengthBaselines, ZstandardSequenceTables.MatchLengthExtraBits);

    private static int[] Extras(int[] baselines, byte[] bits) {
        // Any code byte indexes the table, so every lookup stays in range.
        var extras = new int[256];
        for (int code = 0; code < baselines.Length; code++) extras[code] = baselines[code] | bits[code] << 24;
        return extras;
    }

    /// <summary>One FSE table's encoding arrays in locals, so the hot loop doesn't reload them through the table object.</summary>
    private readonly struct StateCoder {
        private readonly SequenceStates.SymbolTransform[] _symbols;
        private readonly ushort[] _states;
        private readonly int _size;

        internal StateCoder(SequenceStates states) {
            _symbols = states.Symbols;
            _states = states.States;
            _size = states.Size;
        }

        internal int Start(int symbol) => State(symbol, 0, out _);

#if NET8_0_OR_GREATER
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
        private int State(int symbol, int next, out int bits) {
            int value = next + _size;
#if NET8_0_OR_GREATER
            // Codes come from tables the encoder built for these symbols, and successors are below the table size.
            ref readonly SequenceStates.SymbolTransform transform = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(_symbols), symbol);
            bits = transform.Bits(value);
            return Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(_states), transform.Offset + (value >> bits));
#else
            SequenceStates.SymbolTransform transform = _symbols[symbol];
            bits = transform.Bits(value);
            return _states[transform.Offset + (value >> bits)];
#endif
        }

#if NET8_0_OR_GREATER
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
        internal int Precede(int symbol, int next, ref ulong bits, ref int pending) {
            // The chosen state's successor interval is aligned on 2^width.
            // Its low bits are the transition, including the zero-width case.
            int state = State(symbol, next, out int width);
            bits |= (ulong)(uint)(next & ((1 << width) - 1)) << pending;
            pending += width;
            return state;
        }
    }

    /// <summary>Writes one Huffman stream of the literals from <paramref name="start"/> to <paramref name="end"/>, last first.</summary>
    private int WriteHuffmanStream(int[] codes, int start, int end, int cursor) {
        byte[] payload = _payload;
        byte[] literals = _literals;
        ulong bits = 0;
        int pending = 0;
        int index = end - 1;
        // Codes have at most 11 bits, so five fit above the seven that a store of whole bytes can leave.
        for (; index >= start + 4; index -= 5) {
            // No payload that long is kept.
            if (cursor > payload.Length - sizeof(ulong)) return payload.Length;
            Append(codes, literals[index], ref bits, ref pending);
            Append(codes, literals[index - 1], ref bits, ref pending);
            Append(codes, literals[index - 2], ref bits, ref pending);
            Append(codes, literals[index - 3], ref bits, ref pending);
            Append(codes, literals[index - 4], ref bits, ref pending);
            System.Buffers.Binary.BinaryPrimitives.WriteUInt64LittleEndian(payload.AsSpan(cursor, sizeof(ulong)), bits);
            cursor += pending >> 3;
            bits >>= pending & ~7;
            pending &= 7;
        }
        for (; index >= start; index--) Append(codes, literals[index], ref bits, ref pending);
        return Finish(payload, payload.Length - sizeof(uint), cursor, bits, pending);
    }

#if NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
    private static void Append(int[] codes, byte literal, ref ulong bits, ref int pending) {
#if NET8_0_OR_GREATER
        // There is a code for every byte value.
        int code = Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(codes), (nint)literal);
#else
        int code = codes[literal];
#endif
        bits |= (ulong)(uint)(code & 0xFFFF) << pending;
        pending += code >> 16;
    }

#if NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
    private static void Store(byte[] payload, int limit, ref int cursor, ref ulong bits, ref int pending) {
        if (cursor <= limit) {
#if NET8_0_OR_GREATER
            uint word = BitConverter.IsLittleEndian ? (uint)bits : System.Buffers.Binary.BinaryPrimitives.ReverseEndianness((uint)bits);
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(payload), cursor), word);
#else
            System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(cursor, sizeof(uint)), (uint)bits);
#endif
        }
        cursor += sizeof(uint);
        bits >>= 32;
        pending -= 32;
    }

    /// <summary>Stores the whole bytes of at most 63 bits and keeps the rest.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void StoreBytes(byte[] payload, ref int cursor, ref ulong bits, ref int pending) {
        System.Buffers.Binary.BinaryPrimitives.WriteUInt64LittleEndian(payload.AsSpan(cursor, sizeof(ulong)), bits);
        cursor += pending >> 3;
        bits >>= pending & ~7;
        pending &= 7;
    }

    /// <summary>Adds the end marker and stores the remaining bytes.</summary>
    private static int Finish(byte[] payload, int limit, int cursor, ulong bits, int pending) {
        if (pending >= 32) Store(payload, limit, ref cursor, ref bits, ref pending);
        bits |= 1UL << pending;
        pending++;
        for (; pending > 0; pending -= 8, bits >>= 8) {
            if (cursor < payload.Length) payload[cursor] = (byte)bits;
            cursor++;
        }
        return cursor;
    }
}
