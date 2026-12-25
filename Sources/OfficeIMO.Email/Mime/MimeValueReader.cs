namespace OfficeIMO.Email;

/// <summary>
/// Reads the value and the parameters of a structured MIME field. Comments and white space between the tokens are
/// allowed by RFC 2045. Missing separators, quoted values and quotes that never close are not, and
/// <see cref="Recovered"/> tells that one of them was found.
/// </summary>
internal sealed class MimeValueReader {
    // The characters of an unquoted name that end or change it for a strict reader.
    private static readonly char[] NeedsQuotes = { ' ', '\t', '(', ')', ',', '"' };
    private readonly string _input;
    private int _position;
    private bool _hasOpenComment;

    internal MimeValueReader(string input) {
        _input = input;
    }

    internal bool Recovered { get; private set; }

    /// <summary>Reads the media type or disposition. It is empty when the field starts with a parameter.</summary>
    internal string ReadValue() {
        _position = SkipSpace(0);
        if (IsParameterStart(_position, knownOnly: false)) {
            Recovered = true;
            return string.Empty;
        }
        string value;
        if (_position < _input.Length && (_input[_position] == '"' || _input[_position] == '\'')) {
            char quote = _input[_position];
            int close = _input.IndexOf(quote, _position + 1);
            int end = close < 0 ? FindSemicolon(_position) : close;
            value = _input.Substring(_position + 1, Math.Max(0, end - _position - 1)).Trim();
            _position = close < 0 ? end : close + 1;
            Recovered = true;
        } else {
            value = ReadTypeTokens();
        }
        EndField();
        return value;
    }

    /// <summary>Reads the next parameter with its quotes and escapes removed.</summary>
    internal bool TryReadParameter(out string name, out string value) {
        while (_position < _input.Length) {
            _position = SkipSpace(_position);
            if (_position < _input.Length && _input[_position] == ';') {
                _position++;
                continue;
            }
            int start = _position;
            while (_position < _input.Length && _input[_position] != '=' && _input[_position] != ';') _position++;
            if (_position == _input.Length || _input[_position] == ';') continue;
            name = _input.Substring(start, _position - start);
            if (name.IndexOf('(') >= 0) name = MimeDateParser.RemoveComments(name, out _);
            name = name.Trim();
            _position++;
            string baseName = GetBaseName(name);
            bool isFileName = baseName.Equals("name", StringComparison.OrdinalIgnoreCase) ||
                baseName.Equals("filename", StringComparison.OrdinalIgnoreCase);
            // A file name is often written without quotes, and then its parentheses and spaces belong to it.
            _position = isFileName ? SkipWhiteSpace(_position) : SkipSpace(_position);
            if (_position < _input.Length && _input[_position] == '"') value = ReadQuoted();
            else if (isFileName) value = ReadToSemicolon();
            else value = ReadUnquoted();
            if (baseName.Equals("charset", StringComparison.OrdinalIgnoreCase)) value = TrimCharset(value);
            if (name.Length > 0) return true;
        }
        name = value = string.Empty;
        return false;
    }

    private string ReadTypeTokens() {
        var result = new StringBuilder();
        while (true) {
            int start = _position;
            while (_position < _input.Length && !IsWhiteSpace(_input[_position]) && _input[_position] != ';' &&
                   _input[_position] != ',' && _input[_position] != '(' && _input[_position] != '"') _position++;
            result.Append(_input, start, _position - start);
            int next = SkipSpace(_position);
            // White space and comments may surround the slash.
            bool continues = next > _position && next < _input.Length && result.Length > 0 &&
                (_input[next] == '/' || result[result.Length - 1] == '/' && IsTokenCharacter(_input[next]));
            if (!continues) return result.ToString();
            _position = next;
        }
    }

    private string ReadToSemicolon() {
        int start = _position;
        _position = FindSemicolon(_position);
        string value = _input.Substring(start, _position - start).Trim();
        Recovered |= value.IndexOfAny(NeedsQuotes) >= 0;
        return value;
    }

    private string ReadUnquoted() {
        int start = _position;
        int end = -1;
        while (_position < _input.Length && _input[_position] != ';') {
            char current = _input[_position];
            if (current != ',' && !IsWhiteSpace(current)) {
                _position++;
                continue;
            }
            int next = SkipSpace(current == ',' ? _position + 1 : _position);
            bool isEnd = current != ',' && (next == _input.Length || _input[next] == ';');
            if (isEnd || IsParameterStart(next, knownOnly: true)) {
                Recovered |= !isEnd;
                end = _position;
                _position = next;
                break;
            }
            Recovered = true;
            _position = Math.Max(next, _position + 1);
        }
        return _input.Substring(start, (end < 0 ? _position : end) - start).Trim();
    }

    private string ReadQuoted() {
        int open = _position;
        int firstClose = -1;
        for (int index = open + 1; index < _input.Length; index++) {
            if (_input[index] == '\\') {
                index++;
                continue;
            }
            if (_input[index] != '"') continue;
            if (firstClose < 0) firstClose = index;
            int next = SkipSpace(index + 1);
            if (next < _input.Length && _input[next] != ';') {
                if (_input[next] == ',') next = SkipSpace(next + 1);
                // A quote inside a name that its mailer did not escape is followed by the rest of that name.
                if (!IsParameterStart(next, knownOnly: true)) {
                    // Going on after a skipped comment keeps nested comments from being read again at each quote.
                    index = next - 1;
                    continue;
                }
            }
            string value = Unescape(_input.Substring(open + 1, index - open - 1));
            Recovered |= index != firstClose;
            _position = index + 1;
            EndField();
            return value;
        }
        Recovered = true;
        int end = FindSemicolon(firstClose < 0 ? open : firstClose);
        _position = end;
        return Unescape(_input.Substring(open + 1, end - open - 1)).Trim().Trim('"');
    }

    // The next parameter should follow a semicolon. Some mailers write a comma or nothing.
    private void EndField() {
        _position = SkipSpace(_position);
        if (_position >= _input.Length || _input[_position] == ';') return;
        Recovered = true;
        if (_input[_position] == ',') _position = SkipSpace(_position + 1);
        if (!IsParameterStart(_position, knownOnly: false)) _position = FindSemicolon(_position);
    }

    private bool IsParameterStart(int position, bool knownOnly) {
        int start = position;
        while (position < _input.Length && (IsTokenCharacter(_input[position]) || _input[position] == '*')) position++;
        int end = position;
        position = SkipWhiteSpace(position);
        if (end == start || position >= _input.Length || _input[position] != '=') return false;
        return !knownOnly || MimeValueParser.IsKnownParameter(GetBaseName(_input.Substring(start, end - start)));
    }

    private int FindSemicolon(int position) {
        int found = _input.IndexOf(';', position);
        return found < 0 ? _input.Length : found;
    }

    private int SkipSpace(int position) {
        while (true) {
            position = SkipWhiteSpace(position);
            if (position >= _input.Length || _input[position] != '(' || _hasOpenComment) return position;
            int depth = 0;
            int index = position;
            for (; index < _input.Length; index++) {
                char current = _input[index];
                if (current == '\\') index++;
                else if (current == '(') depth++;
                else if (current == ')' && --depth == 0) break;
            }
            if (index >= _input.Length) {
                // Remembered, so many unclosed comments are not each searched to the end.
                _hasOpenComment = true;
                return position;
            }
            position = index + 1;
        }
    }

    private int SkipWhiteSpace(int position) {
        while (position < _input.Length && IsWhiteSpace(_input[position])) position++;
        return position;
    }

    private static string GetBaseName(string name) {
        int star = name.IndexOf('*');
        return star < 0 ? name : name.Substring(0, star);
    }

    // A comment can follow without a space, and some mailers use single quotes. Neither is part of a charset name.
    private string TrimCharset(string value) {
        int comment = value.IndexOf('(');
        if (comment >= 0) value = value.Substring(0, comment);
        value = value.Trim();
        string name = value.Trim('\'', '"').Trim();
        Recovered |= name.Length != value.Length;
        return name;
    }

    private static string Unescape(string value) => value.IndexOf('\\') < 0
        ? value
        : value.Replace("\\\"", "\"").Replace("\\\\", "\\");

    private static bool IsTokenCharacter(char value) => value >= 'a' && value <= 'z' || value >= 'A' && value <= 'Z' ||
        value >= '0' && value <= '9' || value == '-' || value == '_' || value == '.' || value == '+';

    private static bool IsWhiteSpace(char value) => value == ' ' || value == '\t' || value == '\r' || value == '\n';
}
