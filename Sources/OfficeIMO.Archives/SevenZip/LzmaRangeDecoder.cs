#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
#endif
namespace OfficeIMO.Archives.SevenZip;

/// <summary>Binary arithmetic decoder for one bounded LZMA range-coded segment.</summary>
internal sealed class LzmaRangeDecoder {
    internal const int BoundedInputBufferBytes = 4096;
    private const int ProbabilityScale = 2048;
    private const uint MinimumRange = 1u << 24;
    private readonly Stream _source;
    private long _remaining;
    private uint _interval = uint.MaxValue;
    private uint _value;
    private readonly bool _strictRange;
    private readonly byte[]? _buffer;
    private int _next;
    private int _buffered;

    /// <param name="source">The range-coded bytes.</param>
    /// <param name="size">How many bytes the segment holds at most.</param>
    /// <param name="strictRange">Whether a code outside its interval is corrupt.</param>
    /// <param name="readAhead">Whether the decoder may read ahead within <paramref name="size"/>. Only a segment that must
    /// leave the source at the byte after its end marker, with more data following, reads one byte at a time.</param>
    internal LzmaRangeDecoder(Stream source, long size, bool strictRange = false, bool readAhead = true) {
        _source = source;
        _remaining = size;
        _strictRange = strictRange;
        if (readAhead) _buffer = new byte[(int)Math.Max(1, Math.Min(size, BoundedInputBufferBytes))];
        if (ReadOctet() != 0) throw ArchiveCorruption.Create("The LZMA range stream has an invalid prefix.");
        for (int i = 0; i < 4; i++) _value = (_value << 8) | ReadOctet();
        if (_value == _interval) throw ArchiveCorruption.Create("The LZMA range stream has an invalid initial value.");
    }

    internal bool Finished => _remaining == 0 && _value == 0;

    /// <summary>True when the coder is flushed, as it is after an end marker.</summary>
    internal bool CodeIsZero => _value == 0;

    internal int Bit(ushort[] model, int index) {
        int weight = model[index];
        uint split = (_interval / ProbabilityScale) * (uint)weight;
        if (_value < split) {
            model[index] = (ushort)(weight + (ProbabilityScale - weight) / 32);
            _interval = split;
            Refill();
            return 0;
        }
        model[index] = (ushort)(weight - weight / 32);
        _value -= split;
        _interval -= split;
        Refill();
        return 1;
    }

    internal uint Bypass(int count) {
        uint value = 0;
        for (int i = 0; i < count; i++) {
            _interval /= 2;
            value <<= 1;
            if (_value >= _interval) {
                value |= 1;
                _value -= _interval;
            }
            if (_strictRange && _value >= _interval)
                throw ArchiveCorruption.Create("The LZMA range code is outside its interval.");
            Refill();
        }
        return value;
    }

    internal int Tree(ushort[] model, int start, int bits) {
        int node = 1;
        for (int i = 0; i < bits; i++) node = 2 * node + Bit(model, start + node);
        return node - (1 << bits);
    }

    internal uint ReversedTree(ushort[] model, int start, int bits) {
        int node = 1;
        uint result = 0;
        for (int i = 0; i < bits; i++) {
            int bit = Bit(model, start + node);
            result |= (uint)bit << i;
            node = 2 * node + bit;
        }
        return result;
    }

#if NET8_0_OR_GREATER
    internal bool StrictRange => _strictRange;

    /// <summary>Reads further ahead when fewer than <paramref name="needed"/> bytes are buffered and the segment has more.
    /// A source that ends early is reported when its missing byte is needed.</summary>
    internal void Prepare(int needed) {
        int left = _buffered - _next;
        if (_buffer == null || left >= needed || left >= _remaining) return;
        Buffer.BlockCopy(_buffer, _next, _buffer, 0, left);
        _next = 0;
        _buffered = left;
        int read;
        while (_buffered < needed && (read = _source.Read(_buffer, _buffered, (int)Math.Min(_remaining - _buffered, _buffer.Length - _buffered))) > 0)
            _buffered += read;
    }

    /// <summary>The input that is already buffered.</summary>
    internal ReadOnlySpan<byte> Buffered => new(_buffer, _next, _buffered - _next);

    /// <summary>The coder state, for a decoder that keeps it in locals while it works through <see cref="Buffered"/>.</summary>
    internal (uint Interval, uint Value) State => (_interval, _value);

    /// <summary>Takes back the state and the number of buffered bytes that were used.</summary>
    internal void Advance(uint interval, uint value, int used) {
        _interval = interval;
        _value = value;
        _next += used;
        _remaining -= used;
    }

    /// <summary>The same step as <see cref="Bit(ushort[], int)"/> on state kept in locals. The caller checked that a byte is left.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static int Bit(ref ushort model, ref uint interval, ref uint value, ref byte input, ref nint next) {
        nint bit = 0;
        Step(ref model, ref bit, ref interval, ref value, ref input, ref next);
        return (int)bit;
    }

    /// <summary>Follows a bit tree whose root is <paramref name="model"/> by one bit.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static void Step(ref ushort model, ref nint node, ref uint interval, ref uint value, ref byte input, ref nint next) {
        ref ushort entry = ref Unsafe.Add(ref model, node);
        uint weight = entry;
        uint split = (interval / ProbabilityScale) * weight;
        node += node;
        if (value < split) {
            entry = (ushort)(weight + (ProbabilityScale - weight) / 32);
            interval = split;
        } else {
            entry = (ushort)(weight - weight / 32);
            value -= split;
            interval -= split;
            node++;
        }
        if (interval < MinimumRange) {
            interval <<= 8;
            value = (value << 8) | Unsafe.Add(ref input, next++);
        }
    }

    /// <summary>The same as <see cref="Step"/> without a branch on the bit, for trees whose bits are hard to predict.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static void StepEvenly(ref ushort model, ref nint node, ref uint interval, ref uint value, ref byte input, ref nint next) {
        ref ushort entry = ref Unsafe.Add(ref model, node);
        int weight = entry;
        uint split = (interval / ProbabilityScale) * (uint)weight;
        // All ones when the code lies in the lower part, which is a zero bit.
        int lower = (int)(((long)value - split) >> 63);
        // Rounds as the branches do: down towards one end of the scale, and up from the other.
        entry = (ushort)(weight - ((weight + (lower & (31 - ProbabilityScale))) >> 5));
        interval = split + ((interval - 2 * split) & (uint)~lower);
        value -= split & (uint)~lower;
        node += node + 1 + lower;
        if (interval < MinimumRange) {
            interval <<= 8;
            value = (value << 8) | Unsafe.Add(ref input, next++);
        }
    }

    /// <summary>One bit of even odds, as in <see cref="Bypass"/>.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    internal static uint BypassBit(ref uint interval, ref uint value, ref byte input, ref nint next) {
        interval /= 2;
        // All ones when the code lies in the upper half.
        uint upper = ~(uint)(((long)value - interval) >> 63);
        value -= interval & upper;
        if (interval < MinimumRange) {
            interval <<= 8;
            value = (value << 8) | Unsafe.Add(ref input, next++);
        }
        return upper & 1;
    }

#endif
    private void Refill() {
        if (_interval >= MinimumRange) return;
        _interval <<= 8;
        _value = (_value << 8) | ReadOctet();
    }

    private byte ReadOctet() {
        if (_remaining <= 0) throw ArchiveCorruption.Create("The LZMA range stream ended inside a symbol.");
        int value;
        if (_buffer == null) {
            value = _source.ReadByte();
            if (value < 0) throw ArchiveCorruption.Create("The LZMA range stream is truncated.");
        } else {
            if (_next == _buffered) {
                _buffered = _source.Read(_buffer, 0, (int)Math.Min(_remaining, _buffer.Length));
                if (_buffered == 0) throw ArchiveCorruption.Create("The LZMA range stream is truncated.");
                _next = 0;
            }
            value = _buffer[_next++];
        }
        // Packed completion counts consumed bytes even when the underlying stream has been read ahead.
        _remaining--;
        return (byte)value;
    }
}
