using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Json;

/// <summary>
/// A parser that records the line and column of every value. This file reads strict RFC 8259 JSON; JSON with comments and
/// JSON5 have their own methods, so strict parsing neither pays for them nor accepts anything of theirs.
/// </summary>
internal sealed partial class JsonDataParser {
    internal const int MaxDepth = 512;
    private const int SharedSlots = 128, MaxSharedNameLength = 64, MaxSharedValueLength = 12;
    private const long MaxDigitsBeforeNext = 100_000_000_000_000_000;

    private readonly string _text;
    private readonly bool _rejectDuplicateNames;
    private readonly JsonSyntax _syntax;
    private int _pos;
    private int _line = 1;
    private int _lineStart;

    // Values of the arrays and objects still open, each container's own at the end, so only finished containers
    // allocate and their arrays have the exact size.
    private JsonData[] _items = new JsonData[8];
    private KeyValuePair<string, JsonData>[] _properties = new KeyValuePair<string, JsonData>[8];
    private int _itemCount, _propertyCount;
    private Dictionary<string, int>? _seen;
    private int _seenSize;
    // Decoded text of strings with escapes, and of numbers that need rewriting.
    private char[] _buffer = Array.Empty<char>();
    private int _bufferLength;
    // Names and short texts seen earlier by hash, so the objects of a list share them. The first object has none to share.
    private string?[]? _names, _values;
    private int _objects;

    public JsonDataParser(string text, bool rejectDuplicateNames = false, JsonSyntax syntax = JsonSyntax.Strict) {
        _text = text;
        _rejectDuplicateNames = rejectDuplicateNames;
        _syntax = syntax;
        // A leading byte-order mark is not part of the value.
        if (_text.Length > 0 && _text[0] == '\uFEFF') {
            _pos = 1;
            _lineStart = 1;
        }
    }

    public JsonData ParseDocument() {
        if (_syntax != JsonSyntax.Strict) return ParseRelaxedDocument();
        SkipWhitespace();
        JsonData value = ParseValue(0);
        SkipWhitespace();
        if (_pos < _text.Length) throw Error("Unexpected text after the JSON value");
        return value;
    }

    private JsonData ParseValue(int depth) {
        if (depth > MaxDepth) throw Error("JSON nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture) + " levels");
        if (_pos >= _text.Length) throw Error("Unexpected end of JSON");
        var at = new JsonDataLocation(_line, _pos - _lineStart + 1);
        char c = _text[_pos];
        switch (c) {
            case '{': return ParseObject(depth, at);
            case '[': return ParseArray(depth, at);
            case '"': return JsonData.CreateString(ParseString(), at);
            case 't': ExpectWord("true"); return JsonData.CreateBoolean(true, at);
            case 'f': ExpectWord("false"); return JsonData.CreateBoolean(false, at);
            case 'n': ExpectWord("null"); return JsonData.CreateNull(at);
            default:
                if (c == '-' || (c >= '0' && c <= '9')) return ParseNumber(at);
                throw Error("Unexpected character '" + c + "'");
        }
    }

    private JsonData ParseObject(int depth, JsonDataLocation at) {
        _pos++;
        int start = _propertyCount;
        HashSet<string>? names = null;
        if (++_objects == 2) {
            _names = new string?[SharedSlots];
            _values = new string?[SharedSlots];
        }
        SkipWhitespace();
        if (Peek() == '}') {
            _pos++;
            return FinishObject(start, at);
        }
        while (true) {
            SkipWhitespace();
            if (Peek() != '"') throw Error("Expected a property name in double quotes");
            string name = ParseString(isName: true);
            if (_rejectDuplicateNames && IsRepeated(name, start, ref names)) throw Error("Duplicate JSON property name");
            SkipWhitespace();
            if (Peek() != ':') throw Error("Expected ':' after a property name");
            _pos++;
            SkipWhitespace();
            JsonData value = ParseValue(depth + 1);
            if (_propertyCount == _properties.Length) Array.Resize(ref _properties, _propertyCount * 2);
            _properties[_propertyCount++] = new KeyValuePair<string, JsonData>(name, value);
            SkipWhitespace();
            char next = Peek();
            _pos++;
            if (next == ',') continue;
            if (next == '}') return FinishObject(start, at);
            _pos--;
            throw Error("Expected ',' or '}' in an object");
        }
    }

    /// <summary>Whether the open object has the name already; a set takes over once it has many.</summary>
    private bool IsRepeated(string name, int start, ref HashSet<string>? names) {
        if (names is null && _propertyCount - start < JsonData.LinearLookupLimit) {
            for (int i = start; i < _propertyCount; i++) {
                if (string.Equals(_properties[i].Key, name, StringComparison.Ordinal)) return true;
            }
            return false;
        }
        if (names is null) {
            names = new HashSet<string>(StringComparer.Ordinal);
            for (int i = start; i < _propertyCount; i++) names.Add(_properties[i].Key);
        }
        return !names.Add(name);
    }

    private JsonData FinishObject(int start, JsonDataLocation at) {
        int count = _propertyCount - start;
        if (_rejectDuplicateNames) {
            // Nothing to merge.
        } else if (count <= JsonData.LinearLookupLimit) {
            count = JsonData.MergeRepeatedNames(_properties, start, count, ref _seen);
        } else {
            // Clearing a dictionary takes time in proportion to its size, so one that grew for a far larger object is not reused.
            if (_seenSize > count * 8) _seen = null;
            _seenSize = _seen is null ? count : Math.Max(_seenSize, count);
            count = JsonData.MergeRepeatedNames(_properties, start, count, ref _seen);
            _seen!.Clear();
        }
        _propertyCount = start;
        if (count == 0) return JsonData.FromProperties(Array.Empty<KeyValuePair<string, JsonData>>(), at);
        var properties = new KeyValuePair<string, JsonData>[count];
        Array.Copy(_properties, start, properties, 0, count);
        return JsonData.FromProperties(properties, at);
    }

    private JsonData ParseArray(int depth, JsonDataLocation at) {
        _pos++;
        int start = _itemCount;
        SkipWhitespace();
        if (Peek() == ']') {
            _pos++;
            return JsonData.FromItems(Array.Empty<JsonData>(), at);
        }
        while (true) {
            SkipWhitespace();
            JsonData item = ParseValue(depth + 1);
            if (_itemCount == _items.Length) Array.Resize(ref _items, _itemCount * 2);
            _items[_itemCount++] = item;
            SkipWhitespace();
            char next = Peek();
            _pos++;
            if (next == ',') continue;
            if (next == ']') {
                var items = new JsonData[_itemCount - start];
                Array.Copy(_items, start, items, 0, items.Length);
                _itemCount = start;
                return JsonData.FromItems(items, at);
            }
            _pos--;
            throw Error("Expected ',' or ']' in an array");
        }
    }

    private string ParseString(bool isName = false) {
        string text = _text;
        int start = ++_pos, end = start;
        bool surrogates = false;
        while (end < text.Length) {
            char c = text[end];
            if (c == '"') {
                _pos = end;
                string value = isName ? ReadShared(_names, MaxSharedNameLength, start, end - start) : ReadShared(_values, MaxSharedValueLength, start, end - start);
                if (surrogates) return FinishString(value);
                _pos++;
                return value;
            }
            if (c == '\\') break;
            if (c < 0x20) {
                _pos = end;
                throw Error("Control characters must be escaped in strings");
            }
            surrogates |= c >= '\uD800' && c <= '\uDFFF';
            end++;
        }
        _pos = end;
        _bufferLength = 0;
        for (int i = start; i < _pos; i++) Append(_text[i]);
        while (_pos < _text.Length) {
            char c = _text[_pos];
            if (c == '"') return FinishString(new string(_buffer, 0, _bufferLength));
            if (c < 0x20) throw Error("Control characters must be escaped in strings");
            _pos++;
            if (c != '\\') {
                Append(c);
                continue;
            }
            if (_pos >= _text.Length) break;
            char escape = _text[_pos++];
            switch (escape) {
                case '"': Append('"'); break;
                case '\\': Append('\\'); break;
                case '/': Append('/'); break;
                case 'b': Append('\b'); break;
                case 'f': Append('\f'); break;
                case 'n': Append('\n'); break;
                case 'r': Append('\r'); break;
                case 't': Append('\t'); break;
                case 'u':
                    if (!TryReadHex(out char code)) throw Error("Invalid \\u escape");
                    Append(code);
                    _pos += 4;
                    break;
                default:
                    _pos--;
                    throw Error("Invalid escape '\\" + escape + "'");
            }
        }
        throw Error("Unterminated string");
    }

    private void Append(char c) {
        if (_bufferLength == _buffer.Length) Array.Resize(ref _buffer, Math.Max(64, _bufferLength * 2));
        _buffer[_bufferLength++] = c;
    }

    private bool TryReadHex(out char code) {
        int value = 0;
        code = '\0';
        if (_pos + 4 > _text.Length) return false;
        for (int i = _pos; i < _pos + 4; i++) {
            int digit = HexDigit(_text[i]);
            if (digit < 0) return false;
            value = value * 16 + digit;
        }
        code = (char)value;
        return true;
    }

    private static int HexDigit(char c) =>
        c >= '0' && c <= '9' ? c - '0' : c >= 'a' && c <= 'f' ? c - 'a' + 10 : c >= 'A' && c <= 'F' ? c - 'A' + 10 : -1;

    /// <summary>Gets the text at a position, reusing the string of an equal text read before when it is short.</summary>
    private string ReadShared(string?[]? shared, int maxLength, int start, int length) {
        if (shared is null || length > maxLength) return _text.Substring(start, length);
        // A few characters tell most names apart; a clash only means that a text is not shared.
        int hash = length;
        if (length > 0) hash = unchecked((((hash * 31 + _text[start]) * 31 + _text[start + length / 2]) * 31 + _text[start + (length - 1) * 3 / 4]) * 31 + _text[start + length - 1]);
        ref string? slot = ref shared[(hash ^ hash >> 15) & SharedSlots - 1];
        if (slot is null || slot.Length != length || !IsAt(slot, start)) slot = _text.Substring(start, length);
        return slot;
    }

    private bool IsAt(string value, int start) {
#if NET
        return _text.AsSpan(start, value.Length).SequenceEqual(value);
#else
        return string.CompareOrdinal(value, 0, _text, start, value.Length) == 0;
#endif
    }

    private string FinishString(string value) {
        if (!JsonText.IsWellFormedUtf16(value)) throw Error("A JSON string contains an unpaired surrogate");
        _pos++;
        return value;
    }

    private JsonData ParseNumber(JsonDataLocation at) {
        int start = _pos;
        bool negative = Peek() == '-';
        if (negative) _pos++;
        // The digits as a whole number while they fit, which spares most numbers the way through text.
        long digits = 0;
        bool small = true;
        if (Peek() == '0') {
            _pos++;
        } else if (IsDigit(Peek())) {
            ReadDigits(ref digits, ref small);
        } else {
            throw Error("Invalid number");
        }
        int wholeEnd = _pos, scale = 0;
        if (Peek() == '.') {
            _pos++;
            if (!IsDigit(Peek())) throw Error("Expected a digit after the decimal point");
            ReadDigits(ref digits, ref small);
            scale = _pos - wholeEnd - 1;
        }
        if (Peek() is 'e' or 'E') {
            _pos++;
            if (Peek() is '+' or '-') _pos++;
            if (!IsDigit(Peek())) throw Error("Expected a digit in the exponent");
            while (IsDigit(Peek())) _pos++;
            return JsonData.ParseNumber(_text.Substring(start, _pos - start), at);
        }
        // Negative zero keeps its sign, which a whole number cannot.
        if (small && !(negative && digits == 0) && JsonData.TryCreateSmallNumber(negative ? -digits : digits, scale, at, out JsonData? number)) return number!;
        if (scale == 0) return JsonData.ParseNumber(_text.Substring(start, _pos - start), at);
        // The same value without a decimal point, which reads with fewer copies: 12.5 as 125e-1.
        _bufferLength = 0;
        for (int i = start; i < _pos; i++) {
            if (i != wholeEnd) Append(_text[i]);
        }
        Append('e');
        Append('-');
        foreach (char c in scale.ToString(CultureInfo.InvariantCulture)) Append(c);
        return JsonData.ParseNumber(new string(_buffer, 0, _bufferLength), at);
    }

    private void ReadDigits(ref long digits, ref bool small) {
        for (char c = Peek(); IsDigit(c); c = Peek()) {
            if (digits >= MaxDigitsBeforeNext) small = false;
            else digits = digits * 10 + (c - '0');
            _pos++;
        }
    }

    private void ExpectWord(string word) {
        if (string.CompareOrdinal(_text, _pos, word, 0, word.Length) != 0) throw Error("Unexpected token");
        _pos += word.Length;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private void SkipWhitespace() {
        // Most values follow the last character directly.
        if (_pos >= _text.Length || _text[_pos] <= ' ') SkipBlanks();
    }

    private void SkipBlanks() {
        while (_pos < _text.Length) {
            char c = _text[_pos];
            if (c == '\n') {
                _line++;
                _lineStart = _pos + 1;
            } else if (c == '\r') {
                if (_pos + 1 < _text.Length && _text[_pos + 1] == '\n') _pos++;
                _line++;
                _lineStart = _pos + 1;
            } else if (c != ' ' && c != '\t') {
                return;
            }
            _pos++;
        }
    }

    private char Peek() => _pos < _text.Length ? _text[_pos] : '\0';

    private static bool IsDigit(char c) => c >= '0' && c <= '9';

    private FormatException Error(string message) =>
        new FormatException(message + " at line " + _line.ToString(CultureInfo.InvariantCulture) + ", column " + (_pos - _lineStart + 1).ToString(CultureInfo.InvariantCulture) + ".");
}
