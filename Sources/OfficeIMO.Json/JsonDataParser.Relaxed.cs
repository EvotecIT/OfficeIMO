using System.Globalization;
using System.Numerics;

namespace OfficeIMO.Json;

/// <summary>What JSON with comments and JSON5 1.0.0 (https://spec.json5.org) add to JSON.</summary>
internal sealed partial class JsonDataParser {
    // Writing a hexadecimal number as decimal digits takes time in proportion to the square of its length.
    private const int MaxHexDigits = 1024;
    private const char LineSeparator = '\u2028', ParagraphSeparator = '\u2029';

    private int _blanks;

    /// <summary>Stops parsing a relaxed syntax when canceled.</summary>
    public CancellationToken CancellationToken { private get; set; }

    /// <summary>Keeps each number as JSON text in the source of its value, so 1.50 does not become 1.5.</summary>
    public bool KeepNumberText { private get; set; }

    /// <summary>Keeps every property of an object that repeats a name instead of the last one.</summary>
    public bool KeepRepeatedNames { private get; set; }

    /// <summary>
    /// Rewrites JSON with comments or JSON5 as JSON text for a reader of its own. Numbers keep their text, because such a
    /// reader can tell 3.0 from 3.
    /// </summary>
    public string RewriteAsJson() {
        KeepNumberText = true;
        return ParseDocument().ToStringWithNumberText();
    }

    /// <summary>Limits of the caller that stop parsing as soon as one is exceeded.</summary>
    public JsonParseLimits? Limits { private get; set; }

    private JsonData ParseRelaxedDocument() {
        SkipRelaxedBlanks();
        JsonData value = ParseRelaxedValue(0);
        SkipRelaxedBlanks();
        if (_pos < _text.Length) throw Error("Unexpected text after the JSON value");
        return value;
    }

    private JsonData ParseRelaxedValue(int depth) {
        char c = Peek();
        if (c is '{' or '[') Limits?.Open(depth + 1);
        if (depth > MaxDepth) throw Error("JSON nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture) + " levels");
        var at = new JsonDataLocation(_line, _pos - _lineStart + 1);
        if (c == '{') return ParseRelaxedObject(depth, at);
        if (c == '[') return ParseRelaxedArray(depth, at);
        int start = _pos;
        JsonData value = ParseRelaxedScalar(c, depth, at);
        // A number counts as written, a string as read.
        Limits?.AddScalar(value.Kind == JsonDataKind.Number ? _pos - start : value.Kind == JsonDataKind.String ? value.GetString().Length : 0);
        return value;
    }

    private JsonData ParseRelaxedScalar(char c, int depth, JsonDataLocation at) {
        // Everything else that JSON5 changes; words and errors are the same in every syntax.
        if (_syntax == JsonSyntax.Json5) {
            if (c is '"' or '\'') return JsonData.CreateString(ParseJson5String(c), at);
            if (IsDigit(c) || c is '-' or '+' or '.' || IsNonFinite()) return ParseJson5Number(at);
        }
        if (!KeepNumberText || !(IsDigit(c) || c == '-')) return ParseValue(depth);
        int start = _pos;
        ParseNumber(at);
        string number = _text.Substring(start, _pos - start);
        return JsonData.ParseNumber(number, new JsonDataLocation(at.Line, at.Column, number));
    }

    private JsonData ParseRelaxedObject(int depth, JsonDataLocation at) {
        _pos++;
        int start = _propertyCount;
        HashSet<string>? names = null;
        while (true) {
            // The end can follow a comma as well as the opening brace.
            SkipRelaxedBlanks();
            if (Peek() == '}') break;
            string name = _syntax == JsonSyntax.Json5 ? ParseJson5Name()
                : Peek() == '"' ? ParseString(isName: true)
                : throw Error("Expected a property name in double quotes");
            Limits?.CheckLength(name.Length);
            if (_rejectDuplicateNames && IsRepeated(name, start, ref names)) throw Error("Duplicate JSON property name");
            SkipRelaxedBlanks();
            if (Peek() != ':') throw Error("Expected ':' after a property name");
            _pos++;
            SkipRelaxedBlanks();
            JsonData value = ParseRelaxedValue(depth + 1);
            if (_propertyCount == _properties.Length) Array.Resize(ref _properties, _propertyCount * 2);
            _properties[_propertyCount++] = new KeyValuePair<string, JsonData>(name, value);
            SkipRelaxedBlanks();
            if (Peek() == '}') break;
            if (Peek() != ',') throw Error("Expected ',' or '}' in an object");
            _pos++;
        }
        _pos++;
        if (!KeepRepeatedNames) return FinishObject(start, at);
        var properties = new KeyValuePair<string, JsonData>[_propertyCount - start];
        Array.Copy(_properties, start, properties, 0, properties.Length);
        _propertyCount = start;
        return JsonData.FromProperties(properties, at);
    }

    private JsonData ParseRelaxedArray(int depth, JsonDataLocation at) {
        _pos++;
        int start = _itemCount;
        while (true) {
            SkipRelaxedBlanks();
            if (Peek() == ']') break;
            JsonData item = ParseRelaxedValue(depth + 1);
            if (_itemCount == _items.Length) Array.Resize(ref _items, _itemCount * 2);
            _items[_itemCount++] = item;
            SkipRelaxedBlanks();
            if (Peek() == ']') break;
            if (Peek() != ',') throw Error("Expected ',' or ']' in an array");
            _pos++;
        }
        _pos++;
        var items = new JsonData[_itemCount - start];
        Array.Copy(_items, start, items, 0, items.Length);
        _itemCount = start;
        return JsonData.FromItems(items, at);
    }

    private void SkipRelaxedBlanks() {
        if ((++_blanks & 0x3FF) == 0) CancellationToken.ThrowIfCancellationRequested();
        while (_pos < _text.Length) {
            char c = _text[_pos];
            if (c == '/') SkipComment();
            else if (IsLineBreak(c)) SkipLineBreak();
            else if (c is ' ' or '\t' || (_syntax == JsonSyntax.Json5 && IsJson5Blank(c))) _pos++;
            else return;
        }
    }

    private void SkipComment() {
        char kind = _pos + 1 < _text.Length ? _text[_pos + 1] : '\0';
        if (kind == '/') {
            while (_pos < _text.Length && !IsLineBreak(_text[_pos])) _pos++;
            return;
        }
        if (kind != '*') throw Error("Unexpected character '/'");
        int start = _pos, line = _line, lineStart = _lineStart;
        _pos += 2;
        while (_pos + 1 < _text.Length) {
            char c = _text[_pos];
            if (c == '*' && _text[_pos + 1] == '/') {
                _pos += 2;
                return;
            }
            if (IsLineBreak(c)) SkipLineBreak();
            else _pos++;
        }
        // Where the comment starts helps to find the mistake; the end of the text does not.
        _pos = start;
        _line = line;
        _lineStart = lineStart;
        throw Error("Unterminated comment");
    }

    private bool IsLineBreak(char c) => c is '\n' or '\r' || (c is LineSeparator or ParagraphSeparator && _syntax == JsonSyntax.Json5);

    private void SkipLineBreak() {
        if (_text[_pos] == '\r' && _pos + 1 < _text.Length && _text[_pos + 1] == '\n') _pos++;
        _pos++;
        _line++;
        _lineStart = _pos;
    }

    private static bool IsJson5Blank(char c) =>
        c is '\v' or '\f' or '\u00A0' or '\uFEFF' || (c > '\u00A0' && CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.SpaceSeparator);

    private bool IsNonFinite() => IsAhead("Infinity") || IsAhead("NaN");

    private bool IsAhead(string word) => string.CompareOrdinal(_text, _pos, word, 0, word.Length) == 0;

    private JsonData ParseJson5Number(JsonDataLocation at) {
        int start = _pos;
        string sign = Peek() == '-' ? "-" : string.Empty;
        if (Peek() is '-' or '+') _pos++;
        if (IsNonFinite()) {
            _pos = start;
            throw Error("Infinity and NaN cannot be read, because JSON has no value for them");
        }
        bool isHex = Peek() == '0' && _pos + 1 < _text.Length && _text[_pos + 1] is 'x' or 'X';
        string number = sign + (isHex ? ReadHexNumber() : ReadDecimalNumber());
        return JsonData.ParseNumber(number, KeepNumberText ? new JsonDataLocation(at.Line, at.Column, number) : at);
    }

    /// <summary>Reads a number after its sign and returns it as JSON writes it: a digit before the decimal point, and no point without decimals.</summary>
    private string ReadDecimalNumber() {
        int start = _pos;
        if (Peek() == '0') _pos++;
        else SkipDigits();
        int wholeEnd = _pos;
        string whole = wholeEnd == start ? "0" : _text.Substring(start, wholeEnd - start), fraction = string.Empty;
        if (Peek() == '.') {
            _pos++;
            SkipDigits();
            if (_pos - wholeEnd > 1) fraction = _text.Substring(wholeEnd, _pos - wholeEnd);
        }
        if (wholeEnd == start && fraction.Length == 0) throw Error("Invalid number");
        int exponent = _pos;
        if (Peek() is 'e' or 'E') {
            _pos++;
            if (Peek() is '+' or '-') _pos++;
            if (!IsDigit(Peek())) throw Error("Expected a digit in the exponent");
            SkipDigits();
        }
        return whole + fraction + _text.Substring(exponent, _pos - exponent);
    }

    private void SkipDigits() {
        while (IsDigit(Peek())) _pos++;
    }

    private string ReadHexNumber() {
        _pos += 2;
        int start = _pos;
        while (Peek() == '0') _pos++;
        int significant = _pos;
        while (HexDigit(Peek()) >= 0) _pos++;
        if (_pos == start) throw Error("Expected a hexadecimal digit");
        if (_pos - significant > MaxHexDigits) {
            _pos = significant;
            throw Error("Hexadecimal numbers can have at most " + MaxHexDigits.ToString(CultureInfo.InvariantCulture) + " digits");
        }
        // Without a leading zero, the first digit could make the number negative.
        return BigInteger.Parse("0" + _text.Substring(significant, _pos - significant), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture)
            .ToString(CultureInfo.InvariantCulture);
    }

    private string ParseJson5String(char quote) {
        _pos++;
        _bufferLength = 0;
        while (_pos < _text.Length) {
            char c = _text[_pos];
            if (c == quote) return FinishString(new string(_buffer, 0, _bufferLength));
            if (c is '\n' or '\r') throw Error("Line breaks must be escaped in strings");
            _pos++;
            if (c == '\\') {
                ReadJson5Escape();
                continue;
            }
            Append(c);
            // The only line breaks that a string can hold as they are.
            if (c is LineSeparator or ParagraphSeparator) {
                _line++;
                _lineStart = _pos;
            }
        }
        throw Error("Unterminated string");
    }

    /// <summary>Reads an escape after its backslash. A backslash before a line break continues the string on the next line.</summary>
    private void ReadJson5Escape() {
        if (_pos >= _text.Length) throw Error("Unterminated string");
        char escape = _text[_pos];
        if (IsLineBreak(escape)) {
            SkipLineBreak();
            return;
        }
        bool isOctal = escape == '0' && _pos + 1 < _text.Length && IsDigit(_text[_pos + 1]);
        if (isOctal || (escape >= '1' && escape <= '9')) throw Error("Invalid escape '\\" + escape + "'");
        _pos++;
        switch (escape) {
            case 'b': Append('\b'); break;
            case 'f': Append('\f'); break;
            case 'n': Append('\n'); break;
            case 'r': Append('\r'); break;
            case 't': Append('\t'); break;
            case 'v': Append('\v'); break;
            case '0': Append('\0'); break;
            case 'x':
                int high = HexDigit(Peek()), low = _pos + 1 < _text.Length ? HexDigit(_text[_pos + 1]) : -1;
                if (high < 0 || low < 0) throw Error("Invalid \\x escape");
                Append((char)(high * 16 + low));
                _pos += 2;
                break;
            case 'u':
                if (!TryReadHex(out char code)) throw Error("Invalid \\u escape");
                Append(code);
                _pos += 4;
                break;
            default: Append(escape); break;
        }
    }

    private string ParseJson5Name() {
        char quote = Peek();
        if (quote is '"' or '\'') return ParseJson5String(quote);
        int start = _pos, copied = _pos;
        _bufferLength = 0;
        while (_pos < _text.Length) {
            char c = _text[_pos];
            bool isFirst = _pos == start;
            if (c != '\\') {
                bool isPair = char.IsSurrogatePair(_text, _pos);
                if (!IsNameCharacter(c, isPair ? CharUnicodeInfo.GetUnicodeCategory(_text, _pos) : CharUnicodeInfo.GetUnicodeCategory(c), isFirst)) break;
                _pos += isPair ? 2 : 1;
                continue;
            }
            // An escape stands for a character that is allowed here as it is.
            AppendText(copied, _pos);
            _pos++;
            if (Peek() != 'u') throw Error("Only \\u escapes are allowed in a property name without quotes");
            _pos++;
            if (!TryReadHex(out char code) || !IsNameCharacter(code, CharUnicodeInfo.GetUnicodeCategory(code), isFirst)) {
                throw Error("Invalid \\u escape in a property name without quotes");
            }
            Append(code);
            _pos += 4;
            copied = _pos;
        }
        if (_pos == start) throw Error("Expected a property name");
        if (copied == start) return ReadShared(_names, MaxSharedNameLength, start, _pos - start);
        AppendText(copied, _pos);
        return new string(_buffer, 0, _bufferLength);
    }

    private void AppendText(int start, int end) {
        for (int i = start; i < end; i++) Append(_text[i]);
    }

    /// <summary>Whether an ECMAScript 5.1 identifier can hold the character, which is what JSON5 allows without quotes.</summary>
    private static bool IsNameCharacter(char c, UnicodeCategory category, bool isFirst) {
        if (c is '$' or '_') return true;
        switch (category) {
            case UnicodeCategory.UppercaseLetter:
            case UnicodeCategory.LowercaseLetter:
            case UnicodeCategory.TitlecaseLetter:
            case UnicodeCategory.ModifierLetter:
            case UnicodeCategory.OtherLetter:
            case UnicodeCategory.LetterNumber:
                return true;
            case UnicodeCategory.NonSpacingMark:
            case UnicodeCategory.SpacingCombiningMark:
            case UnicodeCategory.DecimalDigitNumber:
            case UnicodeCategory.ConnectorPunctuation:
                return !isFirst;
            default:
                // Zero-width non-joiner and joiner.
                return !isFirst && c is '\u200C' or '\u200D';
        }
    }
}
