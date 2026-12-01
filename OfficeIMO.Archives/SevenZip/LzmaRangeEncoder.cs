namespace OfficeIMO.Archives.SevenZip;

/// <summary>Encodes one size-delimited LZMA range segment.</summary>
internal sealed class LzmaRangeEncoder {
    private readonly Stream _output;
    private ulong _lower;
    private uint _range = uint.MaxValue;
    private byte _pending;
    private int _pendingCount = 1;

    internal LzmaRangeEncoder(Stream output) => _output = output;

    internal void Bit(ushort[] model, int index, int bit) {
        int weight = model[index];
        uint split = (_range >> 11) * (uint)weight;
        if (bit == 0) {
            _range = split;
            model[index] = (ushort)(weight + (2048 - weight) / 32);
        } else {
            _lower += split;
            _range -= split;
            model[index] = (ushort)(weight - weight / 32);
        }
        Normalize();
    }

    internal void Tree(ushort[] model, int start, int bits, int value) {
        int node = 1;
        for (int shift = bits - 1; shift >= 0; shift--) {
            int bit = (value >> shift) & 1;
            Bit(model, start + node, bit);
            node = 2 * node + bit;
        }
    }

    internal void ReversedTree(ushort[] model, int start, int bits, uint value) {
        int node = 1;
        for (int shift = 0; shift < bits; shift++) {
            int bit = (int)(value >> shift) & 1;
            Bit(model, start + node, bit);
            node = 2 * node + bit;
        }
    }

    internal void Bypass(int bits, uint value) {
        for (int shift = bits - 1; shift >= 0; shift--) {
            _range >>= 1;
            if ((value & (1u << shift)) != 0) _lower += _range;
            Normalize();
        }
    }

    internal void Finish() {
        for (int i = 0; i < 5; i++) WriteHighByte();
    }

    private void Normalize() {
        if (_range >= (1u << 24)) return;
        _range <<= 8;
        WriteHighByte();
    }

    private void WriteHighByte() {
        uint low = (uint)_lower;
        uint carry = (uint)(_lower >> 32);
        // Defer a run of 0xff bytes until the next leading value resolves a possible carry.
        if (low < 0xff000000u || carry != 0) {
            _output.WriteByte(unchecked((byte)(_pending + carry)));
            while (--_pendingCount != 0) _output.WriteByte(unchecked((byte)(0xffu + carry)));
            _pending = (byte)(low >> 24);
        }
        _pendingCount++;
        _lower = low << 8;
    }
}
