using System.Globalization;
using System.Text;

namespace OfficeIMO.Access {
    public sealed partial class AccessExpression {
        // Reuse the grammar to locate references. Strings, including doubled
        // quotes and bracketed text, must survive a record-source change verbatim.
        internal AccessExpression MapFields(IReadOnlyDictionary<string, string> names) {
            var result = new StringBuilder(Source.Length);
            int offset = 0;
            new Parser(Source, (start, name) => {
                if (!names.TryGetValue(name, out var replacement))
                    throw new ArgumentException($"Missing mapping for [{name}].", nameof(names));
                result.Append(Source, offset, start - offset).Append(replacement);
                offset = start + name.Length;
            }).Parse();
            if (offset == 0) return this;
            return Parse(result.Append(Source, offset, Source.Length - offset).ToString());
        }

        private sealed class Parser {
            private readonly string _source;
            private int _position;
            private int _operands;
            internal readonly HashSet<string> Fields = new(StringComparer.OrdinalIgnoreCase);
            internal readonly HashSet<string> AggregateFields = new(StringComparer.OrdinalIgnoreCase);
            internal bool HasAggregate;
            internal readonly HashSet<string> TextFields = new(StringComparer.OrdinalIgnoreCase);
            internal readonly HashSet<string> DateFields = new(StringComparer.OrdinalIgnoreCase);
            internal readonly HashSet<string> NonTextFields = new(StringComparer.OrdinalIgnoreCase);
            internal readonly Dictionary<string, EvaluateNode> Calculations = new(StringComparer.OrdinalIgnoreCase);
            private HashSet<string>? _argumentFields;
            internal readonly HashSet<string> NumericFields = new(StringComparer.OrdinalIgnoreCase);
            internal readonly List<(string Left, string Right)> ComparedFields = new();
            internal readonly HashSet<string> OrderedFields = new(StringComparer.OrdinalIgnoreCase);

            private readonly Action<int, string>? _reference;
            internal Parser(string source, Action<int, string>? reference = null) {
                _source = source;
                _reference = reference;
            }

            internal EvaluateNode Parse() {
                Require('=');
                var result = Expression(1, 0);
                if (Peek() != '\0' || _position != _source.Length) throw Invalid();
                return result;
            }

            private EvaluateNode Expression(int minimum, int depth) => Expression(minimum, depth, out _);

            // Track direct field operands through parentheses. A function result
            // such as Len([Title]) has its own type, independent of the field.
            private EvaluateNode Expression(int minimum, int depth, out string? direct) =>
                Expression(minimum, depth, out direct, out _);

            private EvaluateNode Expression(int minimum, int depth, out string? direct, out bool literal) {
                CheckLimits(depth);
                var result = Primary(depth, out direct, out literal);
                while (true) {
                    char op = Peek();
                    bool modulo = op is 'M' or 'm' && IsModOperator();
                    int precedence = modulo ? 4 : op switch {
                        '=' or '<' or '>' => 1, '&' => 2, '+' or '-' => 3, '\\' => 5, '*' or '/' => 6, _ => 0
                    };
                    if (precedence < minimum) return result;
                    if (_argumentFields != null && precedence < 3) throw Invalid();
                    var left = result;
                    if (precedence == 1) {
                        if (!AccessComparisonSyntax.TryRead(_source, ref _position, out var comparison)) throw Invalid();
                        var right = Expression(precedence + 1, depth + 1, out var field, out bool rightLiteral);
                        bool allowText = (direct != null || literal) && (field != null || rightLiteral);
                        if (direct != null && field != null) ComparedFields.Add((direct, field));
                        TrackComparison(direct, rightLiteral, allowText);
                        TrackComparison(field, literal, allowText);
                        result = context => Compare(comparison, left(context), right(context), allowText);
                    } else {
                        if (direct != null && op != '&') NonTextFields.Add(direct);
                        _position += modulo ? 3 : 1;
                        var right = Expression(precedence + 1, depth + 1, out var field);
                        if (field != null && op != '&') NonTextFields.Add(field);
                        result = context => Binary(modulo ? '%' : op, left(context), right(context), context.Culture);
                    }
                    direct = null;
                    literal = false;
                }
            }

            private void TrackComparison(string? field, bool otherIsTextLiteral, bool allowText) {
                if (field == null) return;
                if (allowText) OrderedFields.Add(field);
                else NonTextFields.Add(field);
                if (otherIsTextLiteral) TextFields.Add(field);
            }

            private EvaluateNode Primary(int depth, out string? direct, out bool literal) {
                direct = null;
                literal = false;
                char first = Peek();
                int start = _position;
                if (Take('(')) {
                    var value = Expression(1, depth + 1, out direct, out literal);
                    Require(')');
                    return value;
                }
                if (Take('[')) {
                    string field = FieldName();
                    direct = field;
                    _reference?.Invoke(start + 1, field);
                    (_argumentFields ?? Fields).Add(field);
                    return context => context.Resolve(field);
                }
                // Only row-local, culture-independent operations can feed a summary.
                if (_argumentFields != null && first != '-' && first is not (>= '0' and <= '9')) {
                    string projection = ReadName().ToUpperInvariant();
                    Require('(');
                    if (projection is "DATEPART" or "DATEDIFF" or "WEEKDAY")
                        return AggregateCalendar(projection, depth + 1);
                    var operand = projection switch {
                        "ABS" or "FIX" or "INT" or "SGN" => Expression(1, depth + 1),
                        "LEN" => AggregateText(depth + 1),
                        "YEAR" or "MONTH" or "DAY" or "HOUR" or "MINUTE" or "SECOND" =>
                            AggregateInput(depth + 1, DateFields),
                        _ => throw Invalid()
                    };
                    Require(')');
                    return Function(projection, new List<EvaluateNode> { operand });
                }
                if (Take('"')) {
                    var text = new StringBuilder();
                    while (_position < _source.Length) {
                        char c = _source[_position++];
                        if (c == '"') {
                            if (_position == _source.Length || _source[_position] != '"') {
                                literal = true;
                                string content = text.ToString();
                                return _ => content;
                            }
                            _position++;
                        }
                        text.Append(c);
                    }
                    throw Invalid();
                }
                if (first is '-' or >= '0' and <= '9') {
                    if (first == '-') {
                        _position++;
                        // Keep signed literals intact so Int32.MinValue is representable.
                        if (_position == _source.Length || _source[_position] is not (>= '0' and <= '9')) {
                            var operand = Expression(7, depth + 1, out var field);
                            if (field != null) NonTextFields.Add(field);
                            return context => Binary('-', 0, operand(context), context.Culture);
                        }
                    }
                    while (_position < _source.Length && _source[_position] is >= '0' and <= '9') _position++;
                    if (!int.TryParse(_source.Substring(start, _position - start), NumberStyles.AllowLeadingSign,
                        CultureInfo.InvariantCulture, out int number)) throw Invalid();
                    return _ => number;
                }
                string name = ReadName();
                string function = name.ToUpperInvariant();
                switch (function) {
                    case "NULL": return _ => null;
                    case "TRUE": return _ => true;
                    case "FALSE": return _ => false;
                }
                Require('(');
                bool statistic = function is "VAR" or "VARP" or "STDEV" or "STDEVP";
                if (statistic || function is "COUNT" or "SUM" or "AVG" or "MIN" or "MAX" or "FIRST" or "LAST") {
                    HasAggregate = true;
                    string? key = null;
                    bool calculated = false;
                    if (function != "COUNT" || !Take('*')) {
                        int argumentStart = _position;
                        var references = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        _argumentFields = references;
                        bool text = StartsTextProjection();
                        if (text && (statistic || function is "SUM" or "AVG")) throw Invalid();
                        var operand = text ? AggregateText(depth + 1, function is "MIN" or "MAX") : Expression(1, depth + 1);
                        _argumentFields = null;
                        AggregateFields.UnionWith(references);
                        string argument = _source.Substring(argumentStart, _position - argumentStart).Trim();
                        if (argument[0] == '[' && argument.IndexOf(']') == argument.Length - 1) {
                            key = argument.Substring(1, argument.Length - 2);
                        } else {
                            key = argument;
                            calculated = true;
                            Calculations[key] = operand;
                        }
                        if (calculated || statistic || function is "SUM" or "AVG") NumericFields.UnionWith(references);
                        else if (function is "MIN" or "MAX") OrderedFields.UnionWith(references);
                    }
                    Require(')');
                    return context => (context.Scope ?? throw new InvalidOperationException(
                        "Supply a group or report scope to evaluate an aggregate.")).Evaluate(function, key, calculated);
                }
                var args = new List<EvaluateNode>();
                if (!Take(')')) {
                    do {
                        if (args.Count == 5) throw Invalid();
                        args.Add(Expression(1, depth + 1, out var field));
                        if (field == null || function == "ISNULL" || (function == "IIF" && args.Count > 1)) continue;
                        if (args.Count == 1 && function is "LEN" or "TRIM" or "LTRIM" or "RTRIM" or "UCASE" or "LCASE" or "LEFT" or "RIGHT" or "MID")
                            TextFields.Add(field);
                        else if ((function, args.Count) is
                            ("YEAR" or "MONTH" or "DAY" or "HOUR" or "MINUTE" or "SECOND" or "DATEVALUE" or "TIMEVALUE" or "WEEKDAY", 1) or
                            ("DATEPART", 2) or ("DATEDIFF", 2 or 3) or ("DATEADD", 3)) DateFields.Add(field);
                        else if (function is "ABS" or "FIX" or "INT" or "SGN") NumericFields.Add(field);
                        else NonTextFields.Add(field);
                    } while (Take(','));
                    Require(')');
                }
                return Function(name, args);
            }

            private void CheckLimits(int depth) {
                if (depth > 32 || ++_operands > 128)
                    throw new NotSupportedException("The expression exceeds the nesting or operand limit.");
            }

            private string ReadName() {
                int start = _position;
                while (_position < _source.Length && _source[_position] is >= 'a' and <= 'z' or >= 'A' and <= 'Z') _position++;
                if (_position == start) throw Invalid();
                return _source.Substring(start, _position - start);
            }

            // Bind the input separately from the type of the projected result.
            private EvaluateNode AggregateInput(int depth, HashSet<string> requiredType, bool ordered = false) {
                CheckLimits(depth);
                Require('[');
                int start = _position;
                string field = FieldName();
                _reference?.Invoke(start, field);
                AggregateFields.Add(field);
                requiredType.Add(field);
                if (ordered) OrderedFields.Add(field);
                return context => context.Resolve(field);
            }

            // Calendar projections bind only date fields. Keep interval and week rules
            // literal so every row uses the same calendar without host defaults.
            private EvaluateNode AggregateCalendar(string name, int depth) {
                var arguments = new List<EvaluateNode>();
                if (name != "WEEKDAY") {
                    CheckLimits(depth);
                    Require('"');
                    int start = _position;
                    while (_position < _source.Length && _source[_position] != '"') _position++;
                    string interval = _source.Substring(start, _position - start).ToLowerInvariant();
                    if (interval is not ("yyyy" or "q" or "m" or "y" or "d" or "w" or "ww" or "h" or "n" or "s"))
                        throw Invalid();
                    Require('"');
                    Require(',');
                    arguments.Add(_ => interval);
                }
                arguments.Add(AggregateInput(depth, DateFields));
                if (name == "DATEDIFF") {
                    Require(',');
                    arguments.Add(AggregateInput(depth, DateFields));
                }
                if (Take(',')) {
                    arguments.Add(CalendarRule(7));
                    if (name != "WEEKDAY" && Take(',')) arguments.Add(CalendarRule(3));
                }
                Require(')');
                return Function(name, arguments);

                EvaluateNode CalendarRule(int maximum) {
                    CheckLimits(depth);
                    int rule = Peek() - '0';
                    if (rule < 1 || rule > maximum) throw Invalid();
                    _position++;
                    return _ => rule;
                }
            }

            private static bool IsTextProjection(string name) =>
                name is "TRIM" or "LTRIM" or "RTRIM" or "LEFT" or "RIGHT" or "MID";

            private bool StartsTextProjection() {
                if (Peek() is not (>= 'a' and <= 'z' or >= 'A' and <= 'Z')) return false;
                int start = _position;
                string name = ReadName().ToUpperInvariant();
                _position = start;
                return IsTextProjection(name);
            }

            private EvaluateNode AggregateText(int depth, bool ordered = false) {
                if (Peek() == '[') return AggregateInput(depth, TextFields, ordered);
                CheckLimits(depth);
                string name = ReadName().ToUpperInvariant();
                if (!IsTextProjection(name)) throw Invalid();
                Require('(');
                var arguments = new List<EvaluateNode> { AggregateText(depth + 1, ordered) };
                if (name is "LEFT" or "RIGHT" or "MID") {
                    Require(',');
                    arguments.Add(SliceLiteral(depth + 1, name == "MID" ? 1 : 0));
                    if (name == "MID" && Take(',')) arguments.Add(SliceLiteral(depth + 1, 0));
                }
                Require(')');
                return Function(name, arguments);
            }

            private EvaluateNode SliceLiteral(int depth, int minimum) {
                CheckLimits(depth);
                if (Peek() is not (>= '0' and <= '9')) throw Invalid();
                int start = _position;
                while (_position < _source.Length && _source[_position] is >= '0' and <= '9') _position++;
                if (!int.TryParse(_source.Substring(start, _position - start), NumberStyles.None,
                    CultureInfo.InvariantCulture, out int value) || value < minimum) throw Invalid();
                return _ => value;
            }

            private string FieldName() {
                int end = _source.IndexOf(']', _position);
                if (end < 0) throw Invalid();
                string field = _source.Substring(_position, end - _position);
                if (string.IsNullOrWhiteSpace(field) || field.Length > 64 || field.IndexOfAny(new[] { '[', '\0' }) >= 0)
                    throw Invalid();
                _position = end + 1;
                return field;
            }

            private bool IsModOperator() {
                int end = _position + 3;
                return end <= _source.Length && string.Compare(_source, _position, "Mod", 0, 3, StringComparison.OrdinalIgnoreCase) == 0 &&
                    (end == _source.Length || !char.IsLetterOrDigit(_source[end]) && _source[end] != '_');
            }

            private char Peek() {
                while (_position < _source.Length && char.IsWhiteSpace(_source[_position])) _position++;
                return _position == _source.Length ? '\0' : _source[_position];
            }

            private bool Take(char expected) {
                if (Peek() != expected) return false;
                _position++;
                return true;
            }

            private void Require(char expected) {
                if (!Take(expected)) throw Invalid();
            }

            private FormatException Invalid() => new FormatException($"Invalid or unsupported Access expression at offset {_position}.");
        }
    }
}
