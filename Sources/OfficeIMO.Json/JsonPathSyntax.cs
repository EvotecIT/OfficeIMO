using System.Collections.Concurrent;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Json;

internal sealed class JsonPathQuery {
    public JsonPathQuery(bool relative, List<JsonPathSegment> segments) {
        Relative = relative;
        Segments = segments;
        IsSingular = true;
        foreach (JsonPathSegment segment in segments) IsSingular &= segment.Single is not null;
        int fixedStart = segments.Count;
        while (fixedStart > 0 && segments[fixedStart - 1].Single is { Kind: JsonPathSelectorKind.Name } or { Kind: JsonPathSelectorKind.Index, Index: >= 0 }) fixedStart--;
        FixedEnd = fixedStart == segments.Count ? Array.Empty<JsonPathSelector>() : new JsonPathSelector[segments.Count - fixedStart];
        for (int i = 0; i < FixedEnd.Length; i++) FixedEnd[i] = segments[fixedStart + i].Single!;
    }

    /// <summary>Whether the query starts at the item a filter tests (<c>@</c>) instead of the document (<c>$</c>).</summary>
    public bool Relative { get; }
    public List<JsonPathSegment> Segments { get; }
    /// <summary>Whether a bracket holds blanks beside its selector, which RFC 9535 does not allow in a compared query.</summary>
    public bool HasBlanksInBrackets { get; set; }

    /// <summary>Whether the query can select one value at most: only single names and indexes, and no recursive descent.</summary>
    public bool IsSingular { get; }

    /// <summary>The names and indexes the query ends with, which are the same in the location of every match.</summary>
    public JsonPathSelector[] FixedEnd { get; }
}

internal sealed class JsonPathSegment {
    public JsonPathSegment(bool descendant, List<JsonPathSelector> selectors) {
        Descendant = descendant;
        Selectors = selectors;
        Single = !descendant && selectors.Count == 1 && selectors[0].Kind is JsonPathSelectorKind.Name or JsonPathSelectorKind.Index ? selectors[0] : null;
    }

    public bool Descendant { get; }
    public List<JsonPathSelector> Selectors { get; }

    /// <summary>The selector of a segment that is one name or index, otherwise null.</summary>
    public JsonPathSelector? Single { get; }
}

internal enum JsonPathSelectorKind : byte { Name, Wildcard, Index, Slice, Filter }

internal sealed class JsonPathSelector {
    public JsonPathSelectorKind Kind;
    public string? Name;
    public long Index;
    public long? Start, End;
    public long Step = 1;
    public JsonPathExpression? Filter;
}

internal enum JsonPathExpressionKind : byte { Or, And, Not, Compare, Literal, Query, Function }

/// <summary>What an expression gives: one value or none, a yes or no, or a list of nodes (RFC 9535 section 2.4.1).</summary>
internal enum JsonPathType : byte { Value, Logical, Nodes }

internal enum JsonPathComparison : byte { Equal, NotEqual, Less, LessOrEqual, Greater, GreaterOrEqual }

internal enum JsonPathFunction : byte { Length, Count, Match, Search, Value }

internal sealed class JsonPathExpression {
    public JsonPathExpressionKind Kind;
    public JsonPathComparison Comparison;
    public JsonPathFunction Function;
    public JsonPathExpression[] Operands = Array.Empty<JsonPathExpression>();
    public JsonData? Literal;
    public JsonPathQuery? Query;
    /// <summary>The compiled pattern of <c>match</c> or <c>search</c> when it is written in the query.</summary>
    public Regex? Pattern;
}

/// <summary>Reads the grammar of RFC 9535, checking the types of function arguments and results on the way.</summary>
internal sealed class JsonPathParser {
    private const long MaxInteger = 9007199254740991;
    // Filters, parentheses and function calls are read recursively.
    private const int MaxDepth = 128;
    private readonly string _text;
    private int _position;
    private int _depth;

    public JsonPathParser(string text) => _text = text;

    private char Current => _position < _text.Length ? _text[_position] : '\0';
    private bool AtEnd => _position >= _text.Length;

    public JsonPathQuery ParseQuery() {
        if (Current != '$') throw Error("a query starts with '$'");
        JsonPathQuery query = ReadQuery();
        if (!AtEnd) throw Error("unexpected text after the query");
        return query;
    }

    private JsonPathQuery ReadQuery() {
        bool relative = Current == '@';
        _position++;
        var segments = new List<JsonPathSegment>();
        bool blanksInBrackets = false;
        while (true) {
            int start = _position;
            SkipBlanks();
            if (Current == '[') {
                int bracket = _position;
                segments.Add(new JsonPathSegment(false, ReadBrackets()));
                blanksInBrackets |= IsBlank(_text[bracket + 1]) || IsBlank(_text[_position - 2]);
            } else if (Current == '.') {
                _position++;
                bool descendant = Current == '.';
                if (descendant) _position++;
                if (descendant && Current == '[') segments.Add(new JsonPathSegment(true, ReadBrackets()));
                else segments.Add(new JsonPathSegment(descendant, new List<JsonPathSelector> { ReadShorthand() }));
            } else {
                // Blanks belong to the query only when a segment follows them.
                _position = start;
                return new JsonPathQuery(relative, segments) { HasBlanksInBrackets = blanksInBrackets };
            }
        }
    }

    private JsonPathSelector ReadShorthand() {
        if (Current == '*') {
            _position++;
            return new JsonPathSelector { Kind = JsonPathSelectorKind.Wildcard };
        }
        int start = _position;
        while (!AtEnd) {
            char c = _text[_position];
            if (char.IsHighSurrogate(c) && _position + 1 < _text.Length && char.IsLowSurrogate(_text[_position + 1])) _position += 2;
            else if (IsNameStart(c) || (_position > start && c is >= '0' and <= '9')) _position++;
            else break;
        }
        if (_position == start) throw Error("a name or '*' has to follow the dot");
        return new JsonPathSelector { Kind = JsonPathSelectorKind.Name, Name = _text.Substring(start, _position - start) };
    }

    private static bool IsNameStart(char c) => c is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or '_' || (c >= 0x80 && !char.IsSurrogate(c));

    private List<JsonPathSelector> ReadBrackets() {
        _position++;
        var selectors = new List<JsonPathSelector>();
        while (true) {
            SkipBlanks();
            selectors.Add(ReadSelector());
            SkipBlanks();
            if (Take(',')) continue;
            if (Take(']')) return selectors;
            throw Error("',' or ']' expected");
        }
    }

    private JsonPathSelector ReadSelector() {
        char c = Current;
        if (c is '\'' or '"') return new JsonPathSelector { Kind = JsonPathSelectorKind.Name, Name = ReadString() };
        if (c == '*') {
            _position++;
            return new JsonPathSelector { Kind = JsonPathSelectorKind.Wildcard };
        }
        if (c == '?') {
            _position++;
            SkipBlanks();
            return new JsonPathSelector { Kind = JsonPathSelectorKind.Filter, Filter = ReadOr() };
        }
        long? first = c == ':' ? null : ReadInteger();
        int afterFirst = _position;
        SkipBlanks();
        if (!Take(':')) {
            _position = afterFirst;
            return new JsonPathSelector { Kind = JsonPathSelectorKind.Index, Index = first!.Value };
        }
        var slice = new JsonPathSelector { Kind = JsonPathSelectorKind.Slice, Start = first };
        SkipBlanks();
        if (IsIntegerStart(Current)) {
            slice.End = ReadInteger();
            SkipBlanks();
        }
        if (Take(':')) {
            SkipBlanks();
            if (IsIntegerStart(Current)) slice.Step = ReadInteger();
        }
        return slice;
    }

    private static bool IsIntegerStart(char c) => c is '-' or >= '0' and <= '9';

    private long ReadInteger() {
        int start = _position;
        if (Current == '-') _position++;
        int digits = _position;
        while (Current is >= '0' and <= '9') _position++;
        int length = _position - digits;
        string text = _text.Substring(start, _position - start);
        if (length == 0) throw Error("a quoted name, an index, a slice, '*' or '?' expected", start);
        if (_text[digits] == '0' && (length > 1 || digits > start)) throw Error("'" + text + "' is not an index; leave out leading zeros and the minus of zero", start);
        if (length > 16 || !long.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long value) || Math.Abs(value) > MaxInteger) {
            throw Error("the index is outside the range of exact integers", start);
        }
        return value;
    }

    private string ReadString() {
        int start = _position;
        char quote = _text[_position++];
        var value = new StringBuilder();
        while (true) {
            if (AtEnd) throw Error("the string has no closing quote", start);
            char c = _text[_position++];
            if (c == quote) return value.ToString();
            if (c < ' ') throw Error("a control character in a string has to be escaped", _position - 1);
            if (c != '\\') {
                value.Append(c);
                if (!char.IsSurrogate(c)) continue;
                if (char.IsLowSurrogate(c) || !char.IsLowSurrogate(Current)) throw Error("half of a surrogate pair", _position - 1);
                value.Append(_text[_position++]);
                continue;
            }
            char escape = Current;
            _position++;
            switch (escape) {
                case 'b': value.Append('\b'); break;
                case 'f': value.Append('\f'); break;
                case 'n': value.Append('\n'); break;
                case 'r': value.Append('\r'); break;
                case 't': value.Append('\t'); break;
                case '/': value.Append('/'); break;
                case '\\': value.Append('\\'); break;
                case 'u':
                    char unit = ReadHex();
                    value.Append(unit);
                    if (!char.IsSurrogate(unit)) break;
                    if (char.IsLowSurrogate(unit) || Current != '\\' || _position + 1 >= _text.Length || _text[_position + 1] != 'u') throw Error("half of a surrogate pair", _position - 6);
                    _position += 2;
                    char low = ReadHex();
                    if (!char.IsLowSurrogate(low)) throw Error("half of a surrogate pair", _position - 6);
                    value.Append(low);
                    break;
                default:
                    if (escape != quote) throw Error("'\\" + escape + "' is not an escape in this string", _position - 2);
                    value.Append(quote);
                    break;
            }
        }
    }

    private char ReadHex() {
        int value = 0;
        for (int i = 0; i < 4; i++) {
            char c = Current;
            int digit = c is >= '0' and <= '9' ? c - '0' : c is >= 'a' and <= 'f' ? c - 'a' + 10 : c is >= 'A' and <= 'F' ? c - 'A' + 10 : -1;
            if (digit < 0) throw Error("four hexadecimal digits have to follow '\\u'");
            value = value * 16 + digit;
            _position++;
        }
        return (char)value;
    }

    // ------------------------------------------------------------------ filters

    private JsonPathExpression ReadOr() {
        if (++_depth > MaxDepth) throw Error("the query nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture) + " levels");
        JsonPathExpression result = ReadList(JsonPathExpressionKind.Or, '|');
        _depth--;
        return result;
    }

    private JsonPathExpression ReadList(JsonPathExpressionKind kind, char symbol) {
        var operands = new List<JsonPathExpression>();
        while (true) {
            operands.Add(kind == JsonPathExpressionKind.Or ? ReadList(JsonPathExpressionKind.And, '&') : ReadBasic());
            int start = _position;
            SkipBlanks();
            if (Current == symbol && _position + 1 < _text.Length && _text[_position + 1] == symbol) {
                _position += 2;
                SkipBlanks();
                continue;
            }
            _position = start;
            return operands.Count == 1 ? operands[0] : new JsonPathExpression { Kind = kind, Operands = operands.ToArray() };
        }
    }

    private JsonPathExpression ReadBasic() {
        int start = _position;
        bool negated = Take('!');
        if (negated) SkipBlanks();
        JsonPathExpression expression;
        if (Take('(')) {
            SkipBlanks();
            expression = ReadOr();
            SkipBlanks();
            if (!Take(')')) throw Error("')' expected");
        } else {
            JsonPathExpression left = ReadOperand();
            int end = _position;
            SkipBlanks();
            if (!negated && TryReadComparison(out JsonPathComparison comparison)) {
                RequireComparable(left, start);
                RefuseBlanksInBrackets(left, start);
                SkipBlanks();
                int rightStart = _position;
                JsonPathExpression right = ReadOperand();
                RequireComparable(right, rightStart);
                RefuseBlanksInBrackets(right, rightStart);
                return new JsonPathExpression { Kind = JsonPathExpressionKind.Compare, Comparison = comparison, Operands = new[] { left, right } };
            }
            _position = end;
            if (left.Kind == JsonPathExpressionKind.Literal) throw Error("a literal has to be compared with something", start);
            if (TypeOf(left) == JsonPathType.Value && left.Kind == JsonPathExpressionKind.Function) throw Error("the function's result has to be compared with something", start);
            expression = left;
        }
        return negated ? new JsonPathExpression { Kind = JsonPathExpressionKind.Not, Operands = new[] { expression } } : expression;
    }

    private bool TryReadComparison(out JsonPathComparison comparison) {
        char first = Current, second = _position + 1 < _text.Length ? _text[_position + 1] : '\0';
        comparison = default;
        switch (first) {
            case '=' when second == '=': comparison = JsonPathComparison.Equal; break;
            case '!' when second == '=': comparison = JsonPathComparison.NotEqual; break;
            case '<': comparison = second == '=' ? JsonPathComparison.LessOrEqual : JsonPathComparison.Less; break;
            case '>': comparison = second == '=' ? JsonPathComparison.GreaterOrEqual : JsonPathComparison.Greater; break;
            default: return false;
        }
        _position += second == '=' ? 2 : 1;
        return true;
    }

    private JsonPathExpression ReadOperand() {
        char c = Current;
        if (c is '@' or '$') {
            if (++_depth > MaxDepth) throw Error("the query nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture) + " levels");
            JsonPathQuery query = ReadQuery();
            _depth--;
            return new JsonPathExpression { Kind = JsonPathExpressionKind.Query, Query = query };
        }
        if (c is '\'' or '"') return Literal(JsonData.CreateString(ReadString()));
        if (IsIntegerStart(c)) return Literal(ReadNumber());
        int start = _position;
        while (Current is >= 'a' and <= 'z' or '_' or >= '0' and <= '9') _position++;
        string name = _text.Substring(start, _position - start);
        if (Current == '(' && name.Length > 0) return ReadFunction(name, start);
        switch (name) {
            case "true": return Literal(JsonData.CreateBoolean(true));
            case "false": return Literal(JsonData.CreateBoolean(false));
            case "null": return Literal(JsonData.CreateNull());
            default: throw Error("a query, a literal or a function expected", start);
        }
    }

    private static JsonPathExpression Literal(JsonData value) => new JsonPathExpression { Kind = JsonPathExpressionKind.Literal, Literal = value };

    private JsonData ReadNumber() {
        int start = _position;
        if (Current == '-') _position++;
        int digits = _position;
        while (Current is >= '0' and <= '9') _position++;
        bool valid = _position > digits && (_text[digits] != '0' || _position == digits + 1);
        if (Take('.')) valid &= SkipDigits();
        if (Current is 'e' or 'E') {
            _position++;
            if (Current is '+' or '-') _position++;
            valid &= SkipDigits();
        }
        string text = _text.Substring(start, _position - start);
        if (!valid) throw Error("'" + text + "' is not a number", start);
        try {
            return JsonData.ParseNumber(text);
        } catch (FormatException exception) {
            throw Error(exception.Message.TrimEnd('.'), start);
        }
    }

    private bool SkipDigits() {
        int start = _position;
        while (Current is >= '0' and <= '9') _position++;
        return _position > start;
    }

    private JsonPathExpression ReadFunction(string name, int start) {
        JsonPathFunction function;
        switch (name) {
            case "length": function = JsonPathFunction.Length; break;
            case "count": function = JsonPathFunction.Count; break;
            case "match": function = JsonPathFunction.Match; break;
            case "search": function = JsonPathFunction.Search; break;
            case "value": function = JsonPathFunction.Value; break;
            default: throw Error("there is no function '" + name + "'; use length, count, match, search or value", start);
        }
        if (++_depth > MaxDepth) throw Error("the query nests deeper than " + MaxDepth.ToString(CultureInfo.InvariantCulture) + " levels");
        _position++;
        var arguments = new List<JsonPathExpression>();
        SkipBlanks();
        while (!Take(')')) {
            if (arguments.Count > 0) {
                if (!Take(',')) throw Error("',' or ')' expected");
                SkipBlanks();
            }
            int argumentStart = _position;
            JsonPathExpression argument = ReadOperand();
            if (function is JsonPathFunction.Count or JsonPathFunction.Value) {
                if (argument.Kind != JsonPathExpressionKind.Query) throw Error(name + "() takes a query", argumentStart);
            } else {
                RequireComparable(argument, argumentStart);
            }
            arguments.Add(argument);
            SkipBlanks();
        }
        _depth--;
        int expected = function is JsonPathFunction.Match or JsonPathFunction.Search ? 2 : 1;
        if (arguments.Count != expected) throw Error(name + "() takes " + (expected == 1 ? "one argument" : "two arguments"), start);
        var expression = new JsonPathExpression { Kind = JsonPathExpressionKind.Function, Function = function, Operands = arguments.ToArray() };
        if (expected == 2 && arguments[1].Literal is { Kind: JsonDataKind.String } pattern) expression.Pattern = JsonPathRegex.TryCreate(pattern.GetString(), function == JsonPathFunction.Match);
        return expression;
    }

    private static JsonPathType TypeOf(JsonPathExpression expression) => expression.Kind switch {
        JsonPathExpressionKind.Literal => JsonPathType.Value,
        JsonPathExpressionKind.Query => JsonPathType.Nodes,
        JsonPathExpressionKind.Function => expression.Function is JsonPathFunction.Match or JsonPathFunction.Search ? JsonPathType.Logical : JsonPathType.Value,
        _ => JsonPathType.Logical
    };

    /// <summary>Checks an operand that has to be one value: a literal, a query that selects one value at most, or a function that returns a value.</summary>
    private void RequireComparable(JsonPathExpression expression, int start) {
        if (expression.Query is { IsSingular: false }) throw Error("the query can select several values; use one with single names and indexes, or value()", start);
        if (TypeOf(expression) == JsonPathType.Logical) throw Error("match() and search() are true or false on their own and cannot be compared or passed on", start);
    }

    private void RefuseBlanksInBrackets(JsonPathExpression expression, int start) {
        if (expression.Query is { HasBlanksInBrackets: true }) throw Error("a query in a comparison cannot have blanks inside its brackets", start);
    }

    // ------------------------------------------------------------------ characters

    private void SkipBlanks() {
        while (IsBlank(Current)) _position++;
    }

    private static bool IsBlank(char c) => c is ' ' or '\t' or '\n' or '\r';

    private bool Take(char c) {
        if (AtEnd || _text[_position] != c) return false;
        _position++;
        return true;
    }

    private FormatException Error(string message, int position = -1) =>
        new FormatException("The JSONPath query is not valid at character " + ((position < 0 ? _position : position) + 1).ToString(CultureInfo.InvariantCulture) + ": " + message + ".");
}

/// <summary>Compiles the regular expressions of <c>match</c> and <c>search</c> (I-Regexp, RFC 9485).</summary>
internal static class JsonPathRegex {
    private const string AnyPair = "[\\uD800-\\uDBFF][\\uDC00-\\uDFFF]";
    // A Unicode category can take thousands of characters to spell out, so a pattern that repeats them has a limit.
    private const int MaxLength = 1_000_000;
    // The two-letter names in the order of UnicodeCategory.
    private const string CategoryNames = "LuLlLtLmLoMnMcMeNdNlNoZsZlZpCcCfCsCoPcPdPsPePiPfPoSmScSkSoCn";
    private static readonly TimeSpan Timeout = TimeSpan.FromSeconds(1);
    private static readonly ConcurrentDictionary<string, string> CategoryPairs = new ConcurrentDictionary<string, string>(StringComparer.Ordinal);

    /// <summary>Returns null for a pattern that is not valid, which makes the function false rather than fail.</summary>
    public static Regex? TryCreate(string pattern, bool whole) {
        try {
            var text = new StringBuilder(pattern.Length + 8);
            if (whole) text.Append("^(?:");
            int i = 0;
            while (i < pattern.Length) {
                if (text.Length > MaxLength) throw new ArgumentException("The pattern is too long.");
                char c = pattern[i];
                if (c == '[') {
                    i = AppendClass(text, pattern, i + 1);
                    continue;
                }
                if (c == '\\' && i + 1 < pattern.Length && pattern[i + 1] is ('p' or 'P')) {
                    // A category outside a class matches what a class with only that category does.
                    int end = pattern.IndexOf('}', i) + 1;
                    if (end == 0) throw new ArgumentException("The property name is not closed.");
                    AppendClass(text, pattern.Substring(i, end - i) + "]", 0);
                    i = end;
                    continue;
                }
                i++;
                if (c == '\\' && i < pattern.Length) text.Append(c).Append(pattern[i++]);
                // The dot of I-Regexp leaves out only \n and \r; the ECMA-262 dot also leaves out U+2028 and U+2029.
                else if (c == '.') text.Append("(?:.|[\\u2028\\u2029])");
                // I-Regexp has no anchors: these are ordinary characters.
                else if (c is '^' or '$') text.Append('\\').Append(c);
                else text.Append(c);
            }
            if (whole) text.Append(")$");
            if (text.Length > MaxLength) throw new ArgumentException("The pattern is too long.");
            return JsonSchemaRegex.Create(text.ToString(), Timeout);
        } catch (ArgumentException) {
            return null;
        }
    }

    /// <summary>
    /// Appends the character class that starts after its bracket and returns the position after it. An ECMA-262 class
    /// matches one UTF-16 unit, so members outside the Basic Multilingual Plane become alternatives of surrogate pairs.
    /// </summary>
    private static int AppendClass(StringBuilder text, string pattern, int i) {
        bool negated = i < pattern.Length && pattern[i] == '^';
        if (negated) i++;
        // The members in the Basic Multilingual Plane as they are written, and the pairs.
        var units = new StringBuilder();
        var pairs = new StringBuilder();
        // \D and its like hold every pair as well.
        bool anyPair = false, simple = !negated;
        int start = i;
        while (i < pattern.Length && pattern[i] != ']') {
            int low = ReadMember(pattern, ref i, out string written, out bool complement);
            string categoryPairs = low < 0 ? GetCategoryPairs(written) : string.Empty;
            if (categoryPairs.Length > 0) {
                if (pairs.Length > 0) pairs.Append('|');
                pairs.Append(categoryPairs);
                if (pairs.Length > MaxLength) throw new ArgumentException("The pattern is too long.");
            }
            anyPair |= complement;
            if (low < 0 || i + 1 >= pattern.Length || pattern[i] != '-' || pattern[i + 1] == ']') {
                if (low > char.MaxValue) AppendPairs(pairs, low, low);
                else units.Append(written);
                continue;
            }
            i++;
            int high = ReadMember(pattern, ref i, out string end, out complement);
            anyPair |= complement;
            if (high < low && (high >= 0 || low > char.MaxValue)) throw new ArgumentException("The range is not in order.");
            if (high > char.MaxValue) AppendPairs(pairs, Math.Max(low, char.MaxValue + 1), high);
            if (low <= char.MaxValue) units.Append(written).Append('-').Append(high > char.MaxValue ? "\\uFFFF" : end);
            if (low < 0xD800 && high > 0xDFFF) simple = false;
        }
        if (i >= pattern.Length || i == start) throw new ArgumentException("The character class is empty or not closed.");
        if (simple && !anyPair && pairs.Length == 0) {
            text.Append('[').Append(units).Append(']');
            return i + 1;
        }
        text.Append("(?:");
        if (negated) {
            text.Append("[^\\uD800-\\uDFFF").Append(units).Append(']');
            if (!anyPair) {
                text.Append('|');
                if (pairs.Length > 0) text.Append("(?!").Append(pairs).Append(')');
                text.Append(AnyPair);
            }
        } else {
            if (units.Length > 0) text.Append("(?![\\uD800-\\uDFFF])[").Append(units).Append(']');
            if (units.Length > 0 && (anyPair || pairs.Length > 0)) text.Append('|');
            if (anyPair) text.Append(AnyPair);
            else text.Append(pairs);
        }
        text.Append(')');
        return i + 1;
    }

    /// <summary>Reads one character or escape of a class; returns its code point, or -1 for an escape that stands for several.</summary>
    private static int ReadMember(string pattern, ref int i, out string written, out bool complement) {
        int start = i;
        int value = pattern[i++];
        complement = false;
        if (value == '\\' && i < pattern.Length) {
            char escaped = pattern[i++];
            complement = escaped is 'D' or 'W' or 'S';
            if (escaped is 'p' or 'P') i = pattern.IndexOf('}', i) + 1;
            if (i == 0) throw new ArgumentException("The property name is not closed.");
            value = escaped switch {
                'n' => '\n',
                'r' => '\r',
                't' => '\t',
                _ => escaped is (>= 'a' and <= 'z') or (>= 'A' and <= 'Z') or (>= '0' and <= '9') ? -1 : escaped
            };
        } else if (i < pattern.Length && char.IsSurrogatePair((char)value, pattern[i])) {
            value = char.ConvertToUtf32((char)value, pattern[i++]);
        }
        // Escaped, as a circumflex that comes first would negate the class.
        written = value == '^' ? "\\^" : pattern.Substring(start, i - start);
        return value;
    }

    /// <summary>
    /// Returns alternatives for the surrogate pairs in the category of <c>\p{..}</c>, or outside that of <c>\P{..}</c>.
    /// The text is empty for other escapes, for categories without such characters and for names that do not exist.
    /// </summary>
    private static string GetCategoryPairs(string escape) {
        if (escape.Length is < 5 or > 6 || escape[1] is not ('p' or 'P') || escape[2] != '{') return string.Empty;
        if (CategoryPairs.TryGetValue(escape, out string? known)) return known;
        string name = escape.Substring(3, escape.Length - 4);
        var included = new bool[CategoryNames.Length / 2];
        bool exists = false;
        for (int category = 0; category < included.Length; category++) {
            bool named = string.CompareOrdinal(CategoryNames, category * 2, name, 0, name.Length) == 0;
            exists |= named;
            included[category] = named == (escape[1] == 'p');
        }
        if (!exists) return string.Empty;

        var pairs = new StringBuilder();
        var characters = new char[2048];
        var lows = new StringBuilder();
        string previous = string.Empty;
        char firstHigh = '\uD800';
        for (int high = 0xD800; high <= 0xDC00; high++) {
            lows.Clear();
            if (high < 0xDC00) {
                for (int i = 0; i < 1024; i++) {
                    characters[2 * i] = (char)high;
                    characters[2 * i + 1] = (char)(0xDC00 + i);
                }
                string text = new string(characters);
                int start = -1;
                for (int i = 0; i <= 1024; i++) {
                    bool inside = i < 1024 && included[(int)CharUnicodeInfo.GetUnicodeCategory(text, 2 * i)];
                    if (inside && start < 0) start = i;
                    if (inside || start < 0) continue;
                    lows.AppendFormat(CultureInfo.InvariantCulture, "\\u{0:X4}-\\u{1:X4}", 0xDC00 + start, 0xDC00 + i - 1);
                    start = -1;
                }
            }
            string current = lows.ToString();
            if (current == previous) continue;
            if (previous.Length > 0) {
                if (pairs.Length > 0) pairs.Append('|');
                pairs.AppendFormat(CultureInfo.InvariantCulture, "[\\u{0:X4}-\\u{1:X4}][", (int)firstHigh, high - 1).Append(previous).Append(']');
            }
            previous = current;
            firstHigh = (char)high;
        }
        return CategoryPairs.GetOrAdd(escape, pairs.ToString());
    }

    /// <summary>Appends alternatives that match the surrogate pairs from one code point to another.</summary>
    private static void AppendPairs(StringBuilder pairs, int low, int high) {
        string first = char.ConvertFromUtf32(low), last = char.ConvertFromUtf32(high);
        if (first[0] == last[0]) {
            AppendPairs(pairs, first[0], first[0], first[1], last[1]);
            return;
        }
        AppendPairs(pairs, first[0], first[0], first[1], '\uDFFF');
        if (last[0] - first[0] > 1) AppendPairs(pairs, (char)(first[0] + 1), (char)(last[0] - 1), '\uDC00', '\uDFFF');
        AppendPairs(pairs, last[0], last[0], '\uDC00', last[1]);
    }

    private static void AppendPairs(StringBuilder pairs, char firstHigh, char lastHigh, char firstLow, char lastLow) {
        if (pairs.Length > 0) pairs.Append('|');
        pairs.AppendFormat(CultureInfo.InvariantCulture, "[\\u{0:X4}-\\u{1:X4}][\\u{2:X4}-\\u{3:X4}]", (int)firstHigh, (int)lastHigh, (int)firstLow, (int)lastLow);
    }
}
