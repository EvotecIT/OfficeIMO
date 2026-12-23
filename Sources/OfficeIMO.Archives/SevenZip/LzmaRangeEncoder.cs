namespace OfficeIMO.Archives.SevenZip;

/// <summary>Encodes one size-delimited LZMA range segment.</summary>
internal sealed class LzmaRangeEncoder {
    private Stream _output;
    private readonly byte[] _buffer = new byte[1 << 14];
    private int _buffered;
    private long _flushed;
    private ulong _lower;
    private uint _range = uint.MaxValue;
    private byte _pending;
    private int _pendingCount = 1;

    internal LzmaRangeEncoder(Stream output) => _output = output;

    /// <summary>Starts another segment after <see cref="Finish"/>, reusing the buffer.</summary>
    internal void Restart(Stream output) {
        _output = output;
        _flushed = 0;
        _lower = 0;
        _range = uint.MaxValue;
        _pending = 0;
        _pendingCount = 1;
    }

    /// <summary>Bytes produced so far, counting those held back for a possible carry.</summary>
    internal long Written => _flushed + _buffered + _pendingCount;

    internal void Bit(ushort[] model, int index, int bit) {
        uint range = _range;
        ulong lower = _lower;
        Encode(model, index, bit, ref range, ref lower);
        _range = range;
        _lower = lower;
    }

    internal void Tree(ushort[] model, int start, int bits, int value) {
        uint range = _range;
        ulong lower = _lower;
        int node = 1;
        for (int shift = bits - 1; shift >= 0; shift--) {
            int bit = (value >> shift) & 1;
            Encode(model, start + node, bit, ref range, ref lower);
            node = 2 * node + bit;
        }
        _range = range;
        _lower = lower;
    }

    internal void ReversedTree(ushort[] model, int start, int bits, uint value) {
        uint range = _range;
        ulong lower = _lower;
        int node = 1;
        for (int shift = 0; shift < bits; shift++) {
            int bit = (int)(value >> shift) & 1;
            Encode(model, start + node, bit, ref range, ref lower);
            node = 2 * node + bit;
        }
        _range = range;
        _lower = lower;
    }

    /// <summary>Encodes a literal against the match byte: bits that agree with it select the matched models,
    /// and after the first disagreement the plain models take over.</summary>
    internal void Literal(ushort[] model, int start, int value, int neighbour, bool matched) {
        uint range = _range;
        ulong lower = _lower;
        int node = 1;
        int shift = 7;
        if (matched) {
            for (; shift >= 0; shift--) {
                int bit = (value >> shift) & 1;
                int expected = (neighbour >> shift) & 1;
                Encode(model, start + (expected + 1) * 256 + node, bit, ref range, ref lower);
                node = 2 * node + bit;
                if (expected != bit) {
                    shift--;
                    break;
                }
            }
        }
        for (; shift >= 0; shift--) {
            int bit = (value >> shift) & 1;
            Encode(model, start + node, bit, ref range, ref lower);
            node = 2 * node + bit;
        }
        _range = range;
        _lower = lower;
    }

    internal void Bypass(int bits, uint value) {
        for (int shift = bits - 1; shift >= 0; shift--) {
            _range >>= 1;
            if ((value & (1u << shift)) != 0) _lower += _range;
            if (_range < 1u << 24) {
                _range <<= 8;
                WriteHighByte();
            }
        }
    }

    internal void Finish() {
        for (int i = 0; i < 5; i++) WriteHighByte();
        Flush();
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    private void Encode(ushort[] model, int index, int bit, ref uint range, ref ulong lower) {
        int weight = model[index];
        uint split = (range >> 11) * (uint)weight;
        // Both outcomes are computed and one is selected, since the bit is unpredictable on dense data.
        uint mask = 0u - (uint)bit;
        lower += split & mask;
        range = (split & ~mask) | ((range - split) & mask);
        int zero = weight + ((2048 - weight) >> 5);
        int one = weight - (weight >> 5);
        model[index] = (ushort)(zero ^ ((zero ^ one) & (int)mask));
        if (range < 1u << 24) {
            range <<= 8;
            _lower = lower;
            WriteHighByte();
            lower = _lower;
        }
    }

    private void WriteHighByte() {
        uint low = (uint)_lower;
        uint carry = (uint)(_lower >> 32);
        // Defer a run of 0xff bytes until the next leading value resolves a possible carry.
        if (low < 0xff000000u || carry != 0) {
            Put(unchecked((byte)(_pending + carry)));
            while (--_pendingCount != 0) Put(unchecked((byte)(0xffu + carry)));
            _pending = (byte)(low >> 24);
        }
        _pendingCount++;
        _lower = low << 8;
    }

    private void Put(byte value) {
        if (_buffered == _buffer.Length) Flush();
        _buffer[_buffered++] = value;
    }

    private void Flush() {
        _output.Write(_buffer, 0, _buffered);
        _flushed += _buffered;
        _buffered = 0;
    }
}
