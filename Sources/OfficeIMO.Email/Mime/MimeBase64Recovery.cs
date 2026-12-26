namespace OfficeIMO.Email;

/// <summary>
/// Decodes base64 that contains a few characters which are not part of it. RFC 2045 section 6.8 asks decoders to ignore
/// them. Text that only claims to be base64 is refused, so it stays available undecoded.
/// </summary>
internal sealed class MimeBase64Recovery {
    private readonly Stream? _output;
    private readonly byte[] _decoded = new byte[3 * 1024];
    private int _decodedCount;
    private int _group;
    private int _groupSymbols;
    private long _symbols;
    private long _ignored;
    private bool _lastWasSymbol;
    private bool _spaceAfterSymbol;
    private long _spacedWords;
    private bool _closedByPadding;

    /// <param name="output">Receives the decoded bytes, or null to validate and measure only.</param>
    internal MimeBase64Recovery(Stream? output) {
        _output = output;
    }

    internal long DecodedLength { get; private set; }

    internal static bool TryMeasure(byte[] input, int offset, int count, out long decodedLength) {
        var decoder = new MimeBase64Recovery(null);
        decoder.Append(input, offset, count);
        bool complete = decoder.TryComplete();
        decodedLength = decoder.DecodedLength;
        return complete;
    }

    internal static bool TryDecode(byte[] input, int offset, int count, out byte[] decoded) {
        decoded = Array.Empty<byte>();
        if (!TryMeasure(input, offset, count, out long length)) return false;
        using var output = new MemoryStream(checked((int)length));
        var decoder = new MimeBase64Recovery(output);
        decoder.Append(input, offset, count);
        decoder.TryComplete();
        decoded = output.ToArray();
        return true;
    }

    internal void Append(byte[] input, int offset, int count) {
        int end = checked(offset + count);
        for (; offset < end; offset++) {
            byte value = input[offset];
            int symbol = GetSymbolValue(value);
            if (symbol >= 0) {
                // Words with spaces between them are text. An encoder writes unbroken lines.
                if (_spaceAfterSymbol) {
                    _spacedWords++;
                    _spaceAfterSymbol = false;
                }
                _symbols++;
                _closedByPadding = false;
                _group = _group << 6 | symbol;
                if (++_groupSymbols == 4) EndGroup();
            } else if (value == '=') {
                // Padding ends a group. More encoded data can follow it when a mailer joined separately encoded pieces.
                if (_groupSymbols > 1) {
                    EndGroup();
                    _closedByPadding = true;
                }
            } else if (value == ' ' || value == '\t') {
                _spaceAfterSymbol = _lastWasSymbol;
            } else if (value == '\r' || value == '\n' || value == '\f' || value == '\v') {
                _spaceAfterSymbol = false;
            } else {
                _ignored++;
                _spaceAfterSymbol = false;
            }
            if (value != ' ' && value != '\t') _lastWasSymbol = symbol >= 0;
        }
    }

    internal bool TryComplete() {
        if (_groupSymbols == 1) {
            // One symbol holds only six bits, so it is left over.
            _ignored++;
            _groupSymbols = 0;
        } else {
            EndGroup();
        }
        Flush();
        // A few lines of text inside a long payload, such as headers that a gateway inserted, are damage and not the content.
        return _spacedWords * 256 <= _symbols && DecodedLength > 0 && _ignored * (_closedByPadding ? 4 : 16) <= _symbols;
    }

    private void EndGroup() {
        int bytes = _groupSymbols - 1;
        if (bytes > 0) {
            int bits = _group << (4 - _groupSymbols) * 6;
            if (_output != null) {
                if (_decodedCount + bytes > _decoded.Length) Flush();
                for (int index = 0; index < bytes; index++) _decoded[_decodedCount++] = (byte)(bits >> 16 - index * 8);
            }
            DecodedLength += bytes;
        }
        _group = _groupSymbols = 0;
    }

    private void Flush() {
        if (_decodedCount > 0) _output!.Write(_decoded, 0, _decodedCount);
        _decodedCount = 0;
    }

    private static int GetSymbolValue(byte value) {
        if (value >= 'A' && value <= 'Z') return value - 'A';
        if (value >= 'a' && value <= 'z') return value - 'a' + 26;
        if (value >= '0' && value <= '9') return value - '0' + 52;
        if (value == '+') return 62;
        return value == '/' ? 63 : -1;
    }
}
