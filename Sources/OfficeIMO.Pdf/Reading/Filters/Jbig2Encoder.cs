namespace OfficeIMO.Pdf.Filters;

/// <summary>
/// Writes one-bit images as an embedded JBIG2 stream with a single arithmetic-coded generic region (ITU-T T.88 6.2 and Annex E).
/// The region stores every pixel. Symbols are never matched, so no character can be replaced by a similar one.
/// </summary>
internal static class Jbig2Encoder {
    // The pixels a template predicts from, as unbroken runs in the two rows above and in the current row: how far each run
    // reaches to the right of the coded pixel, and how many pixels it has. Adaptive pixels are at their nominal places (6.2.5.3).
    private static readonly Template[] Templates = {
        new(rightAbove2: 2, countAbove2: 5, rightAbove1: 3, countAbove1: 7, countCurrent: 4, typicalContext: 0x9B25, new sbyte[] { 3, -1, -3, -1, 2, -2, -2, -2 }),
        new(rightAbove2: 2, countAbove2: 4, rightAbove1: 3, countAbove1: 6, countCurrent: 3, typicalContext: 0x0795, new sbyte[] { 3, -1 }),
        new(rightAbove2: 1, countAbove2: 3, rightAbove1: 2, countAbove1: 5, countCurrent: 2, typicalContext: 0x00E5, new sbyte[] { 2, -1 }),
        new(rightAbove2: 0, countAbove2: 0, rightAbove1: 2, countAbove1: 6, countCurrent: 4, typicalContext: 0x0195, new sbyte[] { 2, -1 })
    };

    internal static int TemplateCount => Templates.Length;

    /// <summary>Encodes packed rows in the PDF convention, where a 0 bit is black.</summary>
    internal static byte[] Encode(byte[] packed, int width, int height, int template, CancellationToken cancellationToken) {
        if (width <= 0 || height <= 0) throw new ArgumentOutOfRangeException(nameof(width), "JBIG2 images require positive dimensions.");
        if (packed.LongLength < ((long)width + 7) / 8 * height) throw new ArgumentException("The image has fewer rows than its height.", nameof(packed));
        Template shape = Templates[template];
        var output = new MemoryStream();
        // Page information: size, unknown resolution, lossless, no stripes.
        WriteSegmentHeader(output, number: 0, type: 48, length: 19);
        WriteInteger(output, width);
        WriteInteger(output, height);
        WriteInteger(output, 0);
        WriteInteger(output, 0);
        output.WriteByte(1);
        output.WriteByte(0);
        output.WriteByte(0);

        byte[] region = EncodeRegion(packed, width, height, shape, cancellationToken);
        WriteSegmentHeader(output, number: 1, type: 39, length: 18 + shape.AdaptivePixels.Length + region.Length);
        WriteInteger(output, width);
        WriteInteger(output, height);
        WriteInteger(output, 0);
        WriteInteger(output, 0);
        output.WriteByte(0);
        output.WriteByte((byte)(template << 1 | 8));
        foreach (sbyte coordinate in shape.AdaptivePixels) output.WriteByte((byte)coordinate);
        output.Write(region, 0, region.Length);
        return output.ToArray();
    }

    private static byte[] EncodeRegion(byte[] packed, int width, int height, Template template, CancellationToken cancellationToken) {
        const int margin = 3;
        int stride = (width + 7) / 8;
        // One byte per pixel for the coded row and the two above it, with white pixels past both ends.
        byte[] above2 = new byte[width + margin], above1 = new byte[width + margin], current = new byte[width + margin];
        var encoder = new ArithmeticEncoder();
        var contexts = new byte[1 << template.CountAbove2 + template.CountAbove1 + template.CountCurrent];
        int mask2 = (1 << template.CountAbove2) - 1, mask1 = (1 << template.CountAbove1) - 1, mask0 = (1 << template.CountCurrent) - 1;
        int shift2 = template.CountAbove1 + template.CountCurrent, shift1 = template.CountCurrent;
        int right2 = template.RightAbove2, right1 = template.RightAbove1;
        bool wasTypical = false;
        for (int y = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            bool typical = true;
            for (int x = 0, row = y * stride; x < width; x++) {
                byte black = (byte)((packed[row + (x >> 3)] >> (7 - (x & 7)) & 1) ^ 1);
                current[x] = black;
                typical &= black == above1[x];
            }
            // Typical prediction: a row equal to the one above costs one decision (6.2.5.7).
            encoder.Encode(contexts, template.TypicalContext, typical != wasTypical ? 1 : 0);
            wasTypical = typical;
            if (!typical) {
                int run2 = 0, run1 = 0, run0 = 0;
                for (int x = 0; x < right2; x++) run2 = run2 << 1 | above2[x];
                for (int x = 0; x < right1; x++) run1 = run1 << 1 | above1[x];
                for (int x = 0; x < width; x++) {
                    run2 = (run2 << 1 | above2[x + right2]) & mask2;
                    run1 = (run1 << 1 | above1[x + right1]) & mask1;
                    int black = current[x];
                    encoder.Encode(contexts, run2 << shift2 | run1 << shift1 | run0, black);
                    run0 = (run0 << 1 | black) & mask0;
                }
            }
            byte[] reused = above2;
            above2 = above1;
            above1 = current;
            current = reused;
        }
        return encoder.Finish();
    }

    private static void WriteSegmentHeader(Stream output, int number, int type, int length) {
        WriteInteger(output, number);
        output.WriteByte((byte)type);
        output.WriteByte(0); // Refers to no other segment.
        output.WriteByte(1); // Belongs to page 1.
        WriteInteger(output, length);
    }

    private static void WriteInteger(Stream output, int value) {
        output.WriteByte((byte)(value >> 24));
        output.WriteByte((byte)(value >> 16));
        output.WriteByte((byte)(value >> 8));
        output.WriteByte((byte)value);
    }

    private sealed class Template {
        internal Template(int rightAbove2, int countAbove2, int rightAbove1, int countAbove1, int countCurrent, int typicalContext, sbyte[] adaptivePixels) {
            RightAbove2 = rightAbove2;
            CountAbove2 = countAbove2;
            RightAbove1 = rightAbove1;
            CountAbove1 = countAbove1;
            CountCurrent = countCurrent;
            TypicalContext = typicalContext;
            AdaptivePixels = adaptivePixels;
        }

        internal int RightAbove2 { get; }
        internal int CountAbove2 { get; }
        internal int RightAbove1 { get; }
        internal int CountAbove1 { get; }
        internal int CountCurrent { get; }
        internal int TypicalContext { get; }
        internal sbyte[] AdaptivePixels { get; }
    }

    // MQ arithmetic encoder (T.88 Annex E.2, the INITENC, CODEMPS, CODELPS, RENORME, BYTEOUT and FLUSH procedures).
    internal sealed class ArithmeticEncoder {
        private byte[] _data = new byte[4096];
        // The byte that a carry can still change. The one before the first is a placeholder and is not written.
        private int _position;
        private uint _c;
        private uint _a = 0x8000;
        private int _ct = 12;

        // Contexts store (index << 1) | mps, as in the decoder.
        internal void Encode(byte[] contexts, int context, int decision) {
            int state = contexts[context] >> 1;
            int mps = contexts[context] & 1;
            uint qe = Jbig2ArithmeticStates.Qe[state];
            _a -= qe;
            if (decision == mps) {
                if ((_a & 0x8000) != 0) {
                    _c += qe;
                    return;
                }
                if (_a < qe) _a = qe;
                else _c += qe;
                state = Jbig2ArithmeticStates.NextMps[state];
            } else {
                if (_a < qe) _c += qe;
                else _a = qe;
                if (Jbig2ArithmeticStates.Switch[state] == 1) mps = 1 - mps;
                state = Jbig2ArithmeticStates.NextLps[state];
            }
            contexts[context] = (byte)(state << 1 | mps);
            do {
                _a <<= 1;
                _c <<= 1;
                if (--_ct == 0) WriteByte();
            } while ((_a & 0x8000) == 0);
        }

        internal byte[] Finish() {
            uint limit = _c + _a;
            _c |= 0xFFFF;
            if (_c >= limit) _c -= 0x8000;
            _c <<= _ct;
            WriteByte();
            _c <<= _ct;
            WriteByte();
            // The marker 0xFF 0xAC ends the data. A last byte 0xFF is already its first half.
            int end = _data[_position] == 0xFF ? _position : _position + 1;
            var result = new byte[end + 1];
            Buffer.BlockCopy(_data, 1, result, 0, end - 1);
            result[end - 1] = 0xFF;
            result[end] = 0xAC;
            return result;
        }

        private void WriteByte() {
            if (_position + 2 >= _data.Length) Array.Resize(ref _data, checked(_data.Length * 2));
            if (_data[_position] != 0xFF && _c >= 0x8000000) {
                _data[_position]++;
                // The carry is spent, except that a byte that became 0xFF needs a stuffed bit after it.
                _c &= 0x7FFFFFF;
            }
            if (_data[_position] == 0xFF) {
                _data[++_position] = (byte)(_c >> 20);
                _c &= 0xFFFFF;
                _ct = 7;
            } else {
                _data[++_position] = (byte)(_c >> 19);
                _c &= 0x7FFFF;
                _ct = 8;
            }
        }
    }
}
