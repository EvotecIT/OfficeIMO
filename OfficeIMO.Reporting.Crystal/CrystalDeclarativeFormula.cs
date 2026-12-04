using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Model;
using Token = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.Token;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Evaluates bound scalar Crystal formulas without mutable report state.</summary>
internal sealed class CrystalDeclarativeFormula(string source, CrystalDeclarativeFormula.Operand result) : ReportExpression(source) {
    internal const int MaximumEvaluationDepth = 64;

    [Flags]
    internal enum PageFields { None = 0, Number = 1, Total = 2 }

    internal sealed record Operand(CrystalSavedFieldType Type, bool RequiresDetailRows,
        Func<ReportScope, CancellationToken, object?> Value, int Depth = 1, PageFields PageUsage = PageFields.None,
        bool IsInteger = false);

    internal bool RequiresDetailRows => result.RequiresDetailRows;
    internal int Depth => result.Depth;
    internal bool IsInteger => result.IsInteger;
    internal PageFields PageUsage => result.PageUsage;
    internal override bool DependsOnPage => PageUsage != PageFields.None;
    internal bool RequiresPageCount => (PageUsage & PageFields.Total) != 0;

    internal static CrystalDeclarativeFormula Compile(string name, string source, CrystalSavedFieldType type,
        Func<string, bool, Operand> resolve) => new(source, new Parser(name, source, resolve).Compile(type));

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(1);
        return result.Value(scope, cancellationToken);
    }

    private sealed class Parser {
        private readonly string _name;
        private readonly CrystalFormulaTokens _tokens;
        private readonly Func<string, bool, Operand> _resolve;
        private Token _current;

        internal Parser(string name, string source, Func<string, bool, Operand> resolve) {
            _name = name;
            _tokens = new CrystalFormulaTokens(source, name);
            _resolve = resolve;
            _current = _tokens.Read();
        }

        internal Operand Compile(CrystalSavedFieldType type) {
            var value = ReadValue(0);
            Require(value.Type == type && _current.Kind == TokenKind.End, "The formula result or trailing syntax is unsupported.");
            Require(value.Depth <= MaximumEvaluationDepth, "The formula exceeds the evaluation depth limit.");
            return value;
        }

        private Operand ReadValue(int depth) {
            Require(depth < 16, "The formula exceeds the conditional nesting limit.");
            var first = ReadPrimary(depth);
            if (!Take(TokenKind.Symbol, "+")) return first;
            var terms = new List<Operand> { first };
            do {
                terms.Add(ReadPrimary(depth));
            } while (Take(TokenKind.Symbol, "+"));
            Require(terms.All(term => term.Type == CrystalSavedFieldType.String), "Concatenation requires text operands.");
            string name = _name;
            return new Operand(CrystalSavedFieldType.String, terms.Any(term => term.RequiresDetailRows), Concatenate,
                1 + terms.Max(term => term.Depth), terms.Aggregate(PageFields.None, (usage, term) => usage | term.PageUsage));

            string? Concatenate(ReportScope scope, CancellationToken token) {
                var result = new StringBuilder();
                foreach (var term in terms) {
                    token.ThrowIfCancellationRequested();
                    if (term.Value(scope, token) is not string text) return null;
                    if (text.Length > CrystalFormulaTokens.MaximumStringCharacters - result.Length) {
                        throw StringTooLong(name);
                    }
                    scope.SpendWork(text.Length + 1L);
                    result.Append(text);
                }
                return result.ToString();
            }
        }

        private Operand ReadPrimary(int depth) {
            if (Take(TokenKind.Word, "Switch")) return ReadSwitch(depth);
            if (Take(TokenKind.Word, "If")) return ReadIf(depth);
            if (_current.Kind == TokenKind.Field) return ReadReference();
            if (Take(TokenKind.Symbol, "(")) {
                var grouped = ReadValue(depth + 1);
                Expect(TokenKind.Symbol, ")");
                return grouped;
            }
            if (Take(TokenKind.Word, "Chr")) {
                Expect(TokenKind.Symbol, "(");
                int code = ReadInteger();
                Require(code is >= 1 and <= 127, "The character is outside the qualified ASCII Chr range.");
                Expect(TokenKind.Symbol, ")");
                return Constant(CrystalSavedFieldType.String, ((char)code).ToString());
            }
            if (Take(TokenKind.Word, "ToText")) return ReadIntegerText();
            return _current.Kind == TokenKind.String ? Constant(CrystalSavedFieldType.String, Read(TokenKind.String)) : ReadNumberLiteral();
        }

        private Operand ReadIf(int depth) {
            var test = ReadComparison(depth + 1);
            Expect(TokenKind.Word, "Then");
            var positive = ReadValue(depth + 1);
            var negative = Take(TokenKind.Word, "Else") ? ReadValue(depth + 1) : DefaultIfResult(positive.Type);
            Require(positive.Type == negative.Type, "The conditional branches have different types.");
            return new Operand(positive.Type, test.RequiresDetailRows || positive.RequiresDetailRows || negative.RequiresDetailRows,
                (scope, token) => test.Evaluate(scope, token) switch {
                    true => positive.Value(scope, token),
                    false => negative.Value(scope, token),
                    null => null
                }, 1 + Math.Max(test.Depth, Math.Max(positive.Depth, negative.Depth)),
                test.PageUsage | positive.PageUsage | negative.PageUsage, IsInteger: positive.IsInteger && negative.IsInteger);
        }

        private Operand DefaultIfResult(CrystalSavedFieldType type) => type switch {
            CrystalSavedFieldType.Number => IntegerConstant(0),
            CrystalSavedFieldType.String => Constant(type, string.Empty),
            _ => throw _tokens.Unsupported(_current.Offset, "This conditional result type requires an explicit Else clause.")
        };

        private Operand ReadIntegerText() {
            Expect(TokenKind.Symbol, "(");
            var input = _current.Kind switch {
                TokenKind.Word => ReadPageCounter(),
                TokenKind.Field => ReadReference(),
                _ => IntegerConstant(ReadInteger())
            };
            Require(input.Type == CrystalSavedFieldType.Number && input.IsInteger, "The qualified ToText format requires a whole integer operand.");
            Expect(TokenKind.Symbol, ",");
            Expect(TokenKind.String, "#");
            Expect(TokenKind.Symbol, ")");
            return new Operand(CrystalSavedFieldType.String, input.RequiresDetailRows,
                (scope, token) => (input.Value(scope, token) as double?)?.ToString("0", scope.Culture), 1 + input.Depth, input.PageUsage);
        }

        private Operand ReadPageCounter() {
            string function = Read(TokenKind.Word);
            bool usesTotal = function.Equals("TotalPageCount", StringComparison.OrdinalIgnoreCase);
            Require(usesTotal || function.Equals("PageNumber", StringComparison.OrdinalIgnoreCase),
                "The special field is outside the qualified ToText binding.");
            var input = _resolve(usesTotal ? "Total Page Count" : "Page Number", true);
            Require(input.PageUsage == (usesTotal ? PageFields.Total : PageFields.Number) && input.Type == CrystalSavedFieldType.Number,
                "ToText requires the declared Crystal page counter.");
            return input;
        }

        private Operand ReadSwitch(int depth) {
            Expect(TokenKind.Symbol, "(");
            var cases = new List<(Comparison Test, Operand Value)>();
            while (!Take(TokenKind.Word, "True")) {
                var test = ReadComparison(depth + 1);
                Expect(TokenKind.Symbol, ",");
                cases.Add((test, ReadValue(depth + 1)));
                Expect(TokenKind.Symbol, ",");
            }
            Expect(TokenKind.Symbol, ",");
            var fallback = ReadValue(depth + 1);
            Expect(TokenKind.Symbol, ")");
            Require(cases.All(item => item.Value.Type == fallback.Type), "Switch results have different types.");
            return new Operand(fallback.Type, fallback.RequiresDetailRows || cases.Any(item => item.Test.RequiresDetailRows || item.Value.RequiresDetailRows),
                Evaluate, 1 + cases.Aggregate(fallback.Depth, (current, item) => Math.Max(current, Math.Max(item.Test.Depth, item.Value.Depth))),
                cases.Aggregate(fallback.PageUsage, (usage, item) => usage | item.Test.PageUsage | item.Value.PageUsage),
                IsInteger: fallback.IsInteger && cases.All(item => item.Value.IsInteger));

            object? Evaluate(ReportScope scope, CancellationToken token) {
                object? selected = null;
                // Crystal evaluates the arguments in order, even after finding the first matching expression.
                foreach (var item in cases) {
                    bool? matches = item.Test.Evaluate(scope, token);
                    if (matches is null) return null;
                    object? value = item.Value.Value(scope, token);
                    if (value is null) return null;
                    if (matches == true && selected is null) selected = value;
                }
                object? otherwise = fallback.Value(scope, token);
                return otherwise is null ? null : selected ?? otherwise;
            }
        }

        private Comparison ReadComparison(int depth) {
            Require(depth < 16, "The formula exceeds the conditional nesting limit.");
            if (Take(TokenKind.Symbol, "(")) {
                var grouped = ReadComparison(depth + 1);
                Expect(TokenKind.Symbol, ")");
                return grouped;
            }
            var left = ReadReference();
            string operation = Read(TokenKind.Symbol);
            Require(left.Type is CrystalSavedFieldType.String or CrystalSavedFieldType.Number,
                "A comparison requires a text or numeric operand.");
            Require(operation is "=" or "<>" || (left.Type == CrystalSavedFieldType.Number && operation is ("<" or "<=" or ">" or ">=")),
                "The comparison operator is unsupported for this operand type.");
            var right = _current.Kind == TokenKind.Field ? ReadReference() : left.Type == CrystalSavedFieldType.String
                ? Constant(CrystalSavedFieldType.String, Read(TokenKind.String)) : ReadNumberLiteral();
            Require(left.Type == right.Type, "The comparison operands have different types.");
            return new Comparison(left, right, operation);
        }

        private Operand ReadNumberLiteral() {
            bool negative = Take(TokenKind.Symbol, "-");
            if (!negative) Take(TokenKind.Symbol, "+");
            var token = _current;
            Require(token.Kind is TokenKind.Integer or TokenKind.Decimal, "The formula contains an unexpected operand.");
            _current = _tokens.Read();
            string digits = negative ? "-" + token.Text : token.Text;
            if (token.Kind == TokenKind.Integer && int.TryParse(digits, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int integer)) {
                return IntegerConstant(integer);
            }
            if (!double.TryParse(digits, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out double number)
                || double.IsNaN(number) || double.IsInfinity(number) || (number == 0 && digits.Any(ch => ch is >= '1' and <= '9'))) {
                throw _tokens.Unsupported(token.Offset, "The numeric literal exceeds the finite Number range.");
            }
            return Constant(CrystalSavedFieldType.Number, number);
        }

        private int ReadInteger() {
            bool negative = Take(TokenKind.Symbol, "-");
            string digits = Read(TokenKind.Integer);
            Require(int.TryParse(negative ? "-" + digits : digits, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture,
                out int number), "The integer literal exceeds the signed integer range.");
            return number;
        }

        private static Operand Constant(CrystalSavedFieldType type, object value) => new(type, false, (_, _) => value);

        private static Operand IntegerConstant(int value) => new(CrystalSavedFieldType.Number, false, (_, _) => (double)value,
            IsInteger: true);

        private Operand ReadReference() {
            var reference = _resolve(Read(TokenKind.Field), false);
            if (reference.Type is not (CrystalSavedFieldType.String or CrystalSavedFieldType.Number)) return reference;
            string name = _name;
            return reference with { Value = ReadCheckedValue };

            object? ReadCheckedValue(ReportScope scope, CancellationToken token) {
                var value = reference.Value(scope, token);
                if (value is string text && text.Length > CrystalFormulaTokens.MaximumStringCharacters) throw StringTooLong(name);
                if (value is double number && (double.IsNaN(number) || double.IsInfinity(number))) {
                    throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The formula requires a finite number.");
                }
                return value;
            }
        }

        private static ReportException StringTooLong(string name) =>
            new("CRYSTAL_FORMULA_RANGE", name, "The text exceeds the Crystal formula length limit.");

        private string Read(TokenKind kind) {
            Require(_current.Kind == kind, "The formula contains an unexpected operand.");
            string text = _current.Text;
            _current = _tokens.Read();
            return text;
        }

        private void Expect(TokenKind kind, string text) =>
            Require(Take(kind, text), $"The formula requires '{text}'.");

        private bool Take(TokenKind kind, string text) {
            if (_current.Kind != kind || !string.Equals(_current.Text, text, StringComparison.OrdinalIgnoreCase)) return false;
            _current = _tokens.Read();
            return true;
        }

        private void Require(bool accepted, string message) {
            if (!accepted) throw _tokens.Unsupported(_current.Offset, message);
        }
    }

    private sealed record Comparison(Operand Left, Operand Right, string Operation) {
        internal bool RequiresDetailRows => Left.RequiresDetailRows || Right.RequiresDetailRows;
        internal int Depth => Math.Max(Left.Depth, Right.Depth);
        internal PageFields PageUsage => Left.PageUsage | Right.PageUsage;

        internal bool? Evaluate(ReportScope scope, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            object? left = Left.Value(scope, token);
            if (left is null) return null;
            object? right = Right.Value(scope, token);
            scope.SpendWork(left is string text ? Math.Min(text.Length, (right as string)?.Length ?? 0) + 1L : 1);
            if (right is null) return null;
            return Operation switch {
                "=" => Equals(left, right),
                "<>" => !Equals(left, right),
                "<" => (double)left < (double)right,
                "<=" => (double)left <= (double)right,
                ">" => (double)left > (double)right,
                ">=" => (double)left >= (double)right,
                _ => throw new InvalidOperationException("The compiled Crystal comparison has an unknown operator.")
            };
        }
    }
}
