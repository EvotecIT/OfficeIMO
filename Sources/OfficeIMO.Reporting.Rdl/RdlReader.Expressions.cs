using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlReader {
    internal const int MaxExpressionDepth = 64;

    private enum RdlOperator {
        Constant, Parameter, ParameterLabel, ParameterCount, PageNumber, PageCount, ExecutionTime,
        Concatenate, Join, Format, Text, If, IsNothing, Not, And, Or,
        Equal, NotEqual, Less, LessOrEqual, Greater, GreaterOrEqual
    }

    /// <summary>Text functions that VB names instead of taking a .NET format pattern.</summary>
    private static readonly HashSet<string> NamedFormats = new(StringComparer.OrdinalIgnoreCase) {
        "General Number", "Currency", "Fixed", "Standard", "Percent", "Scientific", "Yes/No", "True/False", "On/Off",
        "General Date", "Long Date", "Medium Date", "Short Date", "Long Time", "Medium Time", "Short Time"
    };

    /// <summary>An expression read from RDL. The source is the complete original text, so it can be written back unchanged.</summary>
    private abstract class RdlSourceExpression(string source) : ReportExpression(source) {
        internal virtual IEnumerable<string> ParameterNames => Array.Empty<string>();
    }

    /// <summary>One operation over evaluated operands, with Visual Basic rules for missing values and text conversion.</summary>
    private sealed class RdlOperation(string source, RdlOperator kind, RdlSourceExpression[]? operands = null,
        object? value = null, ReportParameter? parameter = null) : RdlSourceExpression(source) {
        private readonly RdlSourceExpression[] _operands = operands ?? Array.Empty<RdlSourceExpression>();

        internal RdlOperator Kind => kind;
        internal object? Value => value;
        internal override bool DependsOnPage => kind is RdlOperator.PageNumber or RdlOperator.PageCount || _operands.Any(item => item.DependsOnPage);
        internal override bool DependsOnPageCount => kind == RdlOperator.PageCount || _operands.Any(item => item.DependsOnPageCount);
        internal override IEnumerable<string> ParameterNames =>
            parameter is null ? _operands.SelectMany(item => item.ParameterNames) : new[] { parameter.Name };

        internal override object? Evaluate(ReportScope scope, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            scope.SpendWork(1);
            switch (kind) {
                case RdlOperator.Constant: return value;
                case RdlOperator.Parameter: return scope.ParameterValue(parameter!.Name);
                case RdlOperator.ParameterLabel: return Labels(scope.ParameterValue(parameter!.Name));
                case RdlOperator.ParameterCount: return scope.ParameterValue(parameter!.Name) is { } current ? Items(current).Length : 0;
                case RdlOperator.PageNumber: return scope.PageNumber;
                case RdlOperator.PageCount: return scope.PageCount ?? 1;
                case RdlOperator.ExecutionTime:
                    return scope.PrintDate ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", nameof(ReportData.PrintDate),
                        "The report shows its print date. Set ReportData.PrintDate.");
                case RdlOperator.If: return _operands[Condition(0) ? 1 : 2].Evaluate(scope, token);
                case RdlOperator.And: return Enumerable.Range(0, _operands.Length).All(Condition);
                case RdlOperator.Or: return Enumerable.Range(0, _operands.Length).Any(Condition);
                case RdlOperator.Not: return !Condition(0);
                case RdlOperator.IsNothing: return Operand(0) is null;
                case RdlOperator.Text: return ToText(Operand(0), scope.Culture);
                case RdlOperator.Concatenate: {
                    var pieces = new string[_operands.Length];
                    for (int i = 0; i < pieces.Length; i++) {
                        pieces[i] = ToText(Operand(i), scope.Culture);
                        scope.SpendWork(pieces[i].Length);
                    }
                    return string.Concat(pieces);
                }
                case RdlOperator.Join: {
                    string separator = ToText(Operand(1), scope.Culture);
                    var items = Operand(0) is { } list ? Items(list) : Array.Empty<object>();
                    scope.SpendWork((long)items.Length * (1 + separator.Length));
                    return string.Join(separator, items.Select(item => ToText(item, scope.Culture)));
                }
                case RdlOperator.Format: {
                    object? input = Operand(0);
                    if (input is not IFormattable formattable) return ToText(input, scope.Culture);
                    try {
                        return formattable.ToString((string)value!, scope.Culture);
                    } catch (Exception exception) when (exception is FormatException or ArgumentOutOfRangeException) {
                        throw new ReportException("RDL_EXPRESSION_FORMAT", Source, "The format pattern does not fit the value.", exception);
                    }
                }
                default: return Compare(Operand(0), Operand(1));
            }

            object? Operand(int index) => _operands[index].Evaluate(scope, token);

            bool Condition(int index) => Operand(index) switch {
                null => false,
                bool condition => condition,
                _ => throw TypeMismatch("A condition must be true or false.")
            };
        }

        private object Labels(object? current) {
            if (current is null) return string.Empty;
            var labels = Items(current).Select(item => parameter!.Choices.FirstOrDefault(choice => Equals(choice.Value, item)) is { Label.Length: > 0 } choice
                ? choice.Label : item).ToArray();
            return current is object[] ? labels : labels[0];
        }

        private static object[] Items(object current) => current as object[] ?? new[] { current };

        private bool Compare(object? left, object? right) {
            // Nothing compares as the empty value of the other operand's type.
            left ??= Empty(right);
            right ??= Empty(left);
            int order;
            if (left is null || right is null) {
                order = 0;
            } else if (left is string text && right is string other) {
                order = string.CompareOrdinal(text, other);
            } else if (left is DateTime date && right is DateTime otherDate) {
                order = date.CompareTo(otherDate);
            } else if (left is bool flag && right is bool otherFlag && kind is RdlOperator.Equal or RdlOperator.NotEqual) {
                order = flag == otherFlag ? 0 : 1;
            } else if (IsNumber(left) && IsNumber(right)) {
                if (left is double or float || right is double or float) {
                    double first = Convert.ToDouble(left, CultureInfo.InvariantCulture), second = Convert.ToDouble(right, CultureInfo.InvariantCulture);
                    if (double.IsNaN(first) || double.IsNaN(second)) return kind == RdlOperator.NotEqual;
                    order = first.CompareTo(second);
                } else {
                    order = Convert.ToDecimal(left, CultureInfo.InvariantCulture).CompareTo(Convert.ToDecimal(right, CultureInfo.InvariantCulture));
                }
            } else {
                throw TypeMismatch("Compare two numbers, two dates, two texts or two true/false values.");
            }
            return kind switch {
                RdlOperator.Equal => order == 0,
                RdlOperator.NotEqual => order != 0,
                RdlOperator.Less => order < 0,
                RdlOperator.LessOrEqual => order <= 0,
                RdlOperator.Greater => order > 0,
                _ => order >= 0
            };
        }

        private static object? Empty(object? other) => other switch {
            null => null,
            string => string.Empty,
            bool => false,
            DateTime => DateTime.MinValue,
            _ => 0
        };

        private static bool IsNumber(object item) =>
            item is decimal or double or float or byte or sbyte or short or ushort or int or uint or long or ulong;

        private static string ToText(object? item, CultureInfo culture) => item switch {
            null => string.Empty,
            string text => text,
            // Visual Basic leaves the clock out of a date at midnight.
            DateTime date => date.ToString(date.TimeOfDay == TimeSpan.Zero ? "d" : "G", culture),
            _ => Convert.ToString(item, culture) ?? string.Empty
        };

        private ReportException TypeMismatch(string message) => new("RDL_EXPRESSION_TYPE", Source, message);
    }

    /// <summary>Parses the supported part of the Visual Basic expression language. Nothing is compiled or run.</summary>
    private sealed class ExpressionParser(string source, ReportExpressionScope context, Func<string, string, ReportException> error) {
        private int _position = 1;
        private int _depth;

        internal RdlSourceExpression Parse() {
            var result = ReadOr();
            SkipSpace();
            return _position == source.Length ? result : throw Unsupported();
        }

        private RdlSourceExpression ReadOr() {
            if (++_depth > MaxExpressionDepth) throw Unsupported();
            var first = ReadAnd();
            List<RdlSourceExpression>? operands = null;
            while (Word("OrElse") || Word("Or")) (operands ??= new List<RdlSourceExpression> { first }).Add(ReadAnd());
            _depth--;
            return operands is null ? first : Combine(RdlOperator.Or, operands.ToArray());
        }

        private RdlSourceExpression ReadAnd() {
            var first = ReadNot();
            List<RdlSourceExpression>? operands = null;
            while (Word("AndAlso") || Word("And")) (operands ??= new List<RdlSourceExpression> { first }).Add(ReadNot());
            return operands is null ? first : Combine(RdlOperator.And, operands.ToArray());
        }

        private RdlSourceExpression ReadNot() {
            int count = 0;
            while (Word("Not")) count++;
            var operand = ReadComparison();
            if (count == 0) return operand;
            operand = Combine(RdlOperator.Not, operand);
            return count % 2 == 1 ? operand : Combine(RdlOperator.Not, operand);
        }

        private RdlSourceExpression ReadComparison() {
            var left = ReadConcatenation();
            if (Symbol("<>")) return Combine(RdlOperator.NotEqual, left, ReadConcatenation());
            if (Symbol("<=")) return Combine(RdlOperator.LessOrEqual, left, ReadConcatenation());
            if (Symbol(">=")) return Combine(RdlOperator.GreaterOrEqual, left, ReadConcatenation());
            if (Symbol("<")) return Combine(RdlOperator.Less, left, ReadConcatenation());
            if (Symbol(">")) return Combine(RdlOperator.Greater, left, ReadConcatenation());
            return Symbol("=") ? Combine(RdlOperator.Equal, left, ReadConcatenation()) : left;
        }

        private RdlSourceExpression ReadConcatenation() {
            var first = ReadOperand();
            List<RdlSourceExpression>? operands = null;
            while (Symbol("&")) (operands ??= new List<RdlSourceExpression> { first }).Add(ReadOperand());
            return operands is null ? first : Combine(RdlOperator.Concatenate, operands.ToArray());
        }

        private RdlSourceExpression ReadOperand() {
            SkipSpace();
            if (Symbol("(")) {
                var inner = ReadOr();
                Expect(")");
                return inner;
            }
            if (Peek() == '"') return Constant(ReadString());
            if (Peek() == '-' || char.IsDigit(Peek()) || Peek() == '.') return Constant(ReadNumber());
            string name = ReadName();
            switch (name.ToUpperInvariant()) {
                case "TRUE": return Constant(true);
                case "FALSE": return Constant(false);
                case "NOTHING": return Constant(null);
                case "VBCRLF": case "VBNEWLINE": case "VBLF": return Constant("\n");
                case "FIELDS": return ReadField();
                case "PARAMETERS": return ReadParameter();
                case "GLOBALS": return ReadGlobal();
                case "IIF": return Call(RdlOperator.If, 3);
                case "ISNOTHING": return Call(RdlOperator.IsNothing, 1);
                case "CSTR": return Call(RdlOperator.Text, 1);
                case "FORMAT": return ReadFormat();
                case "JOIN": return ReadJoin();
                case "SUM": return ReadAggregate(ExpressionKind.Sum);
                case "AVG": return ReadAggregate(ExpressionKind.Average);
                case "COUNT": return ReadAggregate(ExpressionKind.Count);
                case "COUNTDISTINCT": return ReadAggregate(ExpressionKind.CountDistinct);
                case "COUNTROWS": return ReadAggregate(ExpressionKind.CountRows);
                case "MIN": return ReadAggregate(ExpressionKind.Minimum);
                case "MAX": return ReadAggregate(ExpressionKind.Maximum);
                case "FIRST": return ReadAggregate(ExpressionKind.First);
                case "LAST": return ReadAggregate(ExpressionKind.Last);
                default: throw Unsupported();
            }
        }

        private RdlExpression ReadField() {
            string field = ReadFieldReference();
            if (!context.AllowField) throw Unsupported();
            ValidateField(context.Datasets, context.Dataset, field, error);
            return new RdlExpression(source, ExpressionKind.Field, field);
        }

        private string ReadFieldReference() {
            Expect("!");
            string field = ReadName();
            Expect(".");
            return Is(ReadName(), "Value") ? field : throw Unsupported();
        }

        private RdlExpression ReadAggregate(ExpressionKind operation) {
            Expect("(");
            if (!context.AllowAggregate) throw Unsupported();
            string field = string.Empty;
            string? scope = null;
            SkipSpace();
            if (operation == ExpressionKind.CountRows) {
                if (Peek() == '"') scope = ReadString();
            } else {
                if (!Is(ReadName(), "Fields")) throw Unsupported();
                field = ReadFieldReference();
                if (Symbol(",")) scope = ReadString();
            }
            Expect(")");

            string? dataset = context.Dataset;
            if (scope is not null && context.Datasets.ContainsKey(scope)) {
                dataset = scope;
            } else if (scope is not null && !context.ContainingScopes.Contains(scope, StringComparer.Ordinal)) {
                throw error("RDL_SCOPE_UNKNOWN", $"Aggregate scope '{scope}' is not in scope.");
            }
            if (operation != ExpressionKind.CountRows) ValidateField(context.Datasets, dataset, field, error);
            else if (dataset is null) throw error("RDL_SCOPE_UNKNOWN", "CountRows requires a dataset or containing scope.");
            return new RdlExpression(source, operation, field, scope);
        }

        private RdlOperation ReadParameter() {
            var (operation, _) = ReadParameterReference(allowList: false);
            return operation;
        }

        private (RdlOperation Operation, ReportParameter Parameter) ReadParameterReference(bool allowList) {
            Expect("!");
            string name = ReadName();
            Expect(".");
            string property = ReadName();
            if (context.Parameters is null) throw Unsupported();
            if (!context.Parameters.TryGetValue(name, out var parameter)) {
                throw error("RDL_PARAMETER_UNKNOWN", $"The report does not declare the parameter '{name}'.");
            }
            RdlOperator kind = Is(property, "Value") ? RdlOperator.Parameter : Is(property, "Label") ? RdlOperator.ParameterLabel
                : Is(property, "Count") ? RdlOperator.ParameterCount : throw Unsupported();
            // A list has no single value. Join turns it into text.
            if (parameter.AllowsMultipleValues && !allowList && kind != RdlOperator.ParameterCount) throw Unsupported();
            return (new RdlOperation(source, kind, parameter: parameter), parameter);
        }

        private RdlOperation ReadJoin() {
            Expect("(");
            if (!Is(ReadName(), "Parameters")) throw Unsupported();
            var (list, parameter) = ReadParameterReference(allowList: true);
            if (!parameter.AllowsMultipleValues || list.Kind == RdlOperator.ParameterCount) throw Unsupported();
            Expect(",");
            var separator = ReadOr();
            Expect(")");
            return Combine(RdlOperator.Join, list, separator);
        }

        private RdlOperation ReadGlobal() {
            Expect("!");
            string name = ReadName();
            if (Is(name, "ExecutionTime")) return new RdlOperation(source, RdlOperator.ExecutionTime);
            // Page values exist only while a page header or footer is placed. Numbering never restarts, so both counts agree.
            if (!context.AllowPage) throw Unsupported();
            if (Is(name, "PageNumber") || Is(name, "OverallPageNumber")) return new RdlOperation(source, RdlOperator.PageNumber);
            if (Is(name, "TotalPages") || Is(name, "OverallTotalPages")) return new RdlOperation(source, RdlOperator.PageCount);
            throw Unsupported();
        }

        private RdlOperation ReadFormat() {
            Expect("(");
            var input = ReadOr();
            Expect(",");
            SkipSpace();
            string pattern = ReadString();
            Expect(")");
            if (NamedFormats.Contains(pattern)) throw Unsupported();
            // A precision such as D999999999 would produce that many characters.
            if (pattern.Length > 3 && char.IsLetter(pattern[0]) && pattern.Skip(1).All(char.IsDigit)) throw Unsupported();
            return new RdlOperation(source, RdlOperator.Format, new[] { input }, pattern);
        }

        private RdlOperation Call(RdlOperator kind, int count) {
            Expect("(");
            var operands = new RdlSourceExpression[count];
            for (int i = 0; i < count; i++) {
                if (i > 0) Expect(",");
                operands[i] = ReadOr();
            }
            Expect(")");
            return Combine(kind, operands);
        }

        private RdlOperation Combine(RdlOperator kind, params RdlSourceExpression[] operands) => new(source, kind, operands);
        private RdlOperation Constant(object? value) => new(source, RdlOperator.Constant, value: value);

        private string ReadString() {
            SkipSpace();
            if (Peek() != '"') throw Unsupported();
            int start = ++_position;
            while (true) {
                int end = source.IndexOf('"', _position);
                if (end < 0) throw Unsupported();
                _position = end + 1;
                if (Peek() != '"') return source.Substring(start, end - start).Replace("\"\"", "\"");
                _position++;
            }
        }

        private object ReadNumber() {
            int start = _position;
            if (Peek() == '-') _position++;
            while (char.IsDigit(Peek()) || Peek() == '.') _position++;
            string text = source.Substring(start, _position - start);
            if (int.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int whole)) return whole;
            if (long.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long wide)) return wide;
            // A larger whole number would lose digits as a floating-point value.
            if (text.IndexOf('.') < 0) throw Unsupported();
            return double.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture,
                out double number) ? number : throw Unsupported();
        }

        private string ReadName() {
            SkipSpace();
            int start = _position;
            while (char.IsLetterOrDigit(Peek()) || Peek() == '_') _position++;
            return _position > start && !char.IsDigit(source[start]) ? source.Substring(start, _position - start) : throw Unsupported();
        }

        private bool Word(string word) {
            SkipSpace();
            if (string.Compare(source, _position, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) != 0) return false;
            int end = _position + word.Length;
            if (end < source.Length && (char.IsLetterOrDigit(source[end]) || source[end] == '_')) return false;
            _position = end;
            return true;
        }

        private bool Symbol(string symbol) {
            SkipSpace();
            if (string.CompareOrdinal(source, _position, symbol, 0, symbol.Length) != 0) return false;
            _position += symbol.Length;
            return true;
        }

        private void Expect(string symbol) {
            if (!Symbol(symbol)) throw Unsupported();
        }

        private void SkipSpace() {
            while (char.IsWhiteSpace(Peek())) _position++;
        }

        private char Peek() => _position < source.Length ? source[_position] : '\0';
        private static bool Is(string actual, string expected) => string.Equals(actual, expected, StringComparison.OrdinalIgnoreCase);
        private ReportException Unsupported() => error("RDL_UNSUPPORTED", "The expression is outside the supported RDL profile.");
    }
}
