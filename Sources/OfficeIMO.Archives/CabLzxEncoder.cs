namespace OfficeIMO.Archives;

/// <summary>Microsoft Cabinet SDK LZXFMT.DOC, verbatim and uncompressed blocks.
/// Each CFDATA frame is one block. Matches stay in the frame, but the Huffman
/// length deltas refer to the last compressed block in the folder.</summary>
internal sealed class CabLzxEncoder {
    private readonly MemoryStream _output;
    private readonly int[] _positions = new int[1 << 15];
    private bool _hasTrees;
    private int _word;
    private int _used;

    internal CabLzxEncoder(MemoryStream output) => _output = output;

    internal void WriteFrame(byte[] data, int count, bool first) {
        StartBlock(first, 1, count);
        // Complete canonical trees for 256 literals + 30 * 8 match headers,
        // and 249 length footers. Shorter codes go to the first symbols.
        WriteLengths(16, 8, 240);
        WriteLengths(0, 8, 240);
        WriteLengths(7, 7, 242);
        WriteTokens(data, count);
        Align();

        if (_output.Length <= 16 + count) {
            _hasTrees = true;
            return;
        }

        // A stored block replaces the trial block without changing the trees.
        _output.SetLength(0);
        StartBlock(first, 3, count);
        Align();
        for (int i = 0; i < 3; i++) {
            _output.WriteByte(1); // reset each repeated offset to 1
            _output.WriteByte(0);
            _output.WriteByte(0);
            _output.WriteByte(0);
        }
        _output.Write(data, 0, count);
        if ((count & 1) != 0) _output.WriteByte(0);
    }

    private void StartBlock(bool first, int type, int count) {
        if (first) WriteBits(0, 1); // no Intel E8 translation
        WriteBits(type, 3);
        WriteBits(count >> 16, 8);
        WriteBits(count & 0xffff, 16);
    }

    private void WriteLengths(int shorter, int width, int longer) {
        // LZXFMT.DOC's tree table shows addition. CAB readers subtract the
        // code from the previous length, as verified with cabextract.
        // Each range has at most two deltas, so both codes are one bit.
        // On later blocks delta zero repeats every length unchanged.
        int low = _hasTrees ? 0 : 17 - (width + 1);
        for (int i = 0; i < 20; i++)
            WriteBits(i == low || i == low + 1 ? 1 : 0, 4);
        for (int i = 0; i < shorter + longer; i++)
            WriteBits(!_hasTrees && i < shorter ? 1 : 0, 1);
    }

    private void WriteTokens(byte[] data, int count) {
        Array.Clear(_positions, 0, _positions.Length);
        int position = 0;
        while (position < count) {
            int length = 0;
            int distance = 0;
            int limit = Math.Min(257, count - position);
            if (limit >= 3) {
                int hash = ((data[position] * 251 + data[position + 1]) * 251 + data[position + 2]) & 0x7fff;
                int previous = _positions[hash] - 1;
                _positions[hash] = position + 1;
                distance = position - previous;
                if (previous >= 0 && distance <= 32768 - 4) {
                    while (length < limit && data[previous + length] == data[position + length]) length++;
                }
            }

            if (length < 3) {
                int literal = data[position++];
                if (literal < 16) WriteBits(literal, 8);
                else WriteBits(literal + 16, 9);
                continue;
            }

            // Always encode explicit offsets. The top two bits of distance + 2
            // select one of two slots per magnitude, the rest form the footer.
            int offset = distance + 2;
            int footer = 0;
            while ((offset >> footer) >= 4) footer++;
            int slot = 2 * footer + (offset >> footer);
            int header = 256 + slot * 8 + Math.Min(length - 2, 7);
            WriteBits(header + 16, 9);
            if (length >= 9) {
                int symbol = length - 9;
                if (symbol < 7) WriteBits(symbol, 7);
                else WriteBits(symbol + 7, 8);
            }
            WriteBits(offset & ((1 << footer) - 1), footer);
            position += length;
        }
    }

    // Bits run high to low within little-endian 16-bit words.
    private void WriteBits(int value, int width) {
        _word = (_word << width) | value;
        _used += width;
        if (_used < 16) return;
        _used -= 16;
        _output.WriteByte((byte)(_word >> _used));
        _output.WriteByte((byte)(_word >> (_used + 8)));
        _word &= (1 << _used) - 1;
    }

    private void Align() {
        if (_used != 0) WriteBits(0, 16 - _used);
    }
}
