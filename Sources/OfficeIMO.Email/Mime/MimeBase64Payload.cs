namespace OfficeIMO.Email;

/// <summary>
/// Finds readable text after a complete base64 payload. Mailing lists and gateways append plain footers to encoded
/// parts without re-encoding them. Damaged base64 is not mistaken for a footer, so it stays available undecoded.
/// </summary>
internal sealed class MimeBase64Payload {
    private const int LongLine = 40;
    private long _position;
    private long _symbols;
    private long _payloadEnd;
    private int _lineSymbols;
    private int _linePadding;
    private int _firstLineSymbols;
    private bool _lineHasOther;
    private bool _lineHasInnerSpace;
    private bool _lineSpacePending;
    private byte _lineFirst;
    private byte _lineSecond;
    private int _lineLength;
    private bool _afterBlank;
    private bool _padded;
    private bool _ended;
    private bool _rejected;
    private bool _tailStarted;
    private bool _tailHasText;

    /// <summary>Returns the payload byte count when the range is base64 followed by text.</summary>
    internal static bool TryFindTrailingText(byte[] input, int offset, int count, out int payloadCount) {
        var scanner = new MimeBase64Payload();
        scanner.Append(input, offset, count);
        bool found = scanner.TryComplete(out long length);
        payloadCount = (int)length;
        return found;
    }

    internal void Append(byte[] input, int offset, int count) {
        int end = checked(offset + count);
        for (; offset < end && !_rejected; offset++) {
            byte value = input[offset];
            _position++;
            if (value < 0x20 && value != '\t' && value != '\n' && value != '\f' && value != '\r' && value != 0x1B || value == 0x7F) {
                // Control bytes are damage, not a footer. Escape switches the character set in ISO-2022 text.
                _rejected = true;
                return;
            }
            if (value == '\n') {
                EndLine();
                continue;
            }
            if (value == ' ' || value == '\t' || value == '\r') {
                _lineSpacePending = _lineLength > 0;
                continue;
            }
            if (_lineSpacePending) _lineHasInnerSpace = true;
            if (_lineLength == 0) _lineFirst = value;
            else if (_lineLength == 1) _lineSecond = value;
            if (_lineLength < 2) _lineLength++;
            if (value == '=') _linePadding++;
            else if (_linePadding == 0 && IsSymbol(value)) _lineSymbols++;
            else _lineHasOther = true;
        }
    }

    internal bool TryComplete(out long payloadLength) {
        if (_lineLength > 0) EndLine();
        payloadLength = _payloadEnd;
        return !_rejected && _payloadEnd > 0 && _tailHasText;
    }

    private void EndLine() {
        if (_lineLength == 0) {
            _afterBlank = _symbols > 0;
        } else {
            bool encoded = !_lineHasOther && !_lineHasInnerSpace && _lineSymbols > 0 && _linePadding <= 2;
            if (_ended || !TryAcceptLine(encoded)) ReadTailLine(encoded);
        }
        _lineSymbols = _linePadding = _lineLength = 0;
        _lineHasOther = _lineHasInnerSpace = _lineSpacePending = false;
    }

    private bool TryAcceptLine(bool encoded) {
        long total = _symbols + _lineSymbols + _linePadding;
        // An encoder fills every line but the last to the same length and closes the last group.
        bool continues = encoded && !(_afterBlank && _linePadding == 0) &&
            (_firstLineSymbols == 0 || _lineSymbols + _linePadding <= _firstLineSymbols) &&
            (total % 4 == 0 || _firstLineSymbols == 0 || _lineSymbols == _firstLineSymbols);
        if (!continues) {
            _ended = true;
            return false;
        }
        if (_linePadding > 0 && total % 4 != 0) {
            _rejected = true;
            return true;
        }
        if (_firstLineSymbols == 0) _firstLineSymbols = _lineSymbols + _linePadding;
        else if (_lineSymbols < _firstLineSymbols) _ended = true;
        _symbols = total;
        _payloadEnd = _position;
        _padded = _linePadding > 0;
        _ended |= _padded;
        return true;
    }

    private void ReadTailLine(bool encoded) {
        if (!_tailStarted) {
            _tailStarted = true;
            bool separator = _lineLength > 1 && _lineFirst == _lineSecond && !IsSymbol(_lineFirst);
            // Without padding, only a line that reads as text proves that the payload was complete. Base64 can itself be
            // broken up by spaces, so words made of its symbols count only after a blank line.
            bool words = _lineHasInnerSpace && (_lineHasOther || _afterBlank);
            if (_symbols % 4 != 0 || !_padded && !separator && !words) _rejected = true;
        }
        if (encoded && _lineSymbols >= LongLine) _rejected = true;
        if (!encoded) _tailHasText = true;
    }

    private static bool IsSymbol(byte value) => value >= 'A' && value <= 'Z' || value >= 'a' && value <= 'z' ||
        value >= '0' && value <= '9' || value == '+' || value == '/';
}
