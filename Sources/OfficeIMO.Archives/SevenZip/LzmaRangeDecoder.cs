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
        if (ReadOctet() != 0) throw new ArchiveCorruptionException("The LZMA range stream has an invalid prefix.");
        for (int i = 0; i < 4; i++) _value = (_value << 8) | ReadOctet();
        if (_value == _interval) throw new ArchiveCorruptionException("The LZMA range stream has an invalid initial value.");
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
                throw new ArchiveCorruptionException("The LZMA range code is outside its interval.");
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

    private void Refill() {
        if (_interval >= MinimumRange) return;
        _interval <<= 8;
        _value = (_value << 8) | ReadOctet();
    }

    private byte ReadOctet() {
        if (_remaining <= 0) throw new ArchiveCorruptionException("The LZMA range stream ended inside a symbol.");
        int value;
        if (_buffer == null) {
            value = _source.ReadByte();
            if (value < 0) throw new ArchiveCorruptionException("The LZMA range stream is truncated.");
        } else {
            if (_next == _buffered) {
                _buffered = _source.Read(_buffer, 0, (int)Math.Min(_remaining, _buffer.Length));
                if (_buffered == 0) throw new ArchiveCorruptionException("The LZMA range stream is truncated.");
                _next = 0;
            }
            value = _buffer[_next++];
        }
        // Packed completion counts consumed bytes even when the underlying stream has been read ahead.
        _remaining--;
        return (byte)value;
    }
}
