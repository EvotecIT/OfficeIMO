namespace OfficeIMO.Security;

/// <summary>Checks that a JSON assertion is well-formed (RFC 8259) without building a document.</summary>
internal sealed class C2paJson {
    private const int MaximumDepth = 64;
    private readonly string _text;
    private int _position;

    private C2paJson(string text) => _text = text;

    internal static bool IsWellFormed(byte[] data, int offset, int length) {
        string text;
        try {
            text = new System.Text.UTF8Encoding(false, throwOnInvalidBytes: true).GetString(data, offset, length);
        } catch (System.Text.DecoderFallbackException) {
            return false;
        }
        var reader = new C2paJson(text);
        return reader.Value(0) && reader.Peek() == '\0' && reader._position == text.Length;
    }

    private char Peek() {
        while (_position < _text.Length && _text[_position] is ' ' or '\t' or '\r' or '\n') _position++;
        return _position < _text.Length ? _text[_position] : '\0';
    }

    private bool Take(char expected) {
        if (Peek() != expected || expected == '\0') return false;
        _position++;
        return true;
    }

    private bool Value(int depth) {
        if (depth > MaximumDepth) throw new C2paLimitException("A JSON assertion is nested too deeply.");
        switch (Peek()) {
            case '{':
                _position++;
                if (Take('}')) return true;
                do {
                    if (Peek() != '"' || !String() || !Take(':') || !Value(depth + 1)) return false;
                } while (Take(','));
                return Take('}');
            case '[':
                _position++;
                if (Take(']')) return true;
                do {
                    if (!Value(depth + 1)) return false;
                } while (Take(','));
                return Take(']');
            case '"': return String();
            case 't': return Word("true");
            case 'f': return Word("false");
            case 'n': return Word("null");
            default: return Number();
        }
    }

    private bool Word(string word) {
        if (string.CompareOrdinal(_text, _position, word, 0, word.Length) != 0) return false;
        _position += word.Length;
        return true;
    }

    private bool String() {
        for (_position++; _position < _text.Length; _position++) {
            char current = _text[_position];
            if (current == '"') { _position++; return true; }
            if (current < ' ') return false;
            if (current != '\\') continue;
            if (++_position >= _text.Length) return false;
            if (_text[_position] == 'u') {
                for (int digit = 0; digit < 4; digit++) if (++_position >= _text.Length || !Uri.IsHexDigit(_text[_position])) return false;
            } else if ("\"\\/bfnrt".IndexOf(_text[_position]) < 0) {
                return false;
            }
        }
        return false;
    }

    private bool Number() {
        if (_position < _text.Length && _text[_position] == '-') _position++;
        int start = _position;
        if (!Digits() || _text[start] == '0' && _position > start + 1) return false;
        if (_position < _text.Length && _text[_position] == '.') { _position++; if (!Digits()) return false; }
        if (_position < _text.Length && _text[_position] is 'e' or 'E') {
            _position++;
            if (_position < _text.Length && _text[_position] is '+' or '-') _position++;
            return Digits();
        }
        return true;
    }

    private bool Digits() {
        int start = _position;
        while (_position < _text.Length && _text[_position] is >= '0' and <= '9') _position++;
        return _position > start;
    }
}
