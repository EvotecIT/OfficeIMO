using System.Globalization;
using OfficeIMO.Reporting.Model;
using Token = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.Token;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Evaluates bound scalar Crystal formulas with no shared or print-time state.</summary>
internal sealed class CrystalDeclarativeFormula(string source, CrystalDeclarativeFormula.Operand result) : ReportExpression(source) {
    internal const int MaximumEvaluationDepth = 64;

    internal sealed record Operand(CrystalSavedFieldType Type, bool RequiresDetailRows,
        Func<ReportScope, CancellationToken, object?> Value, int Depth = 1);

    internal bool RequiresDetailRows => result.RequiresDetailRows;
    internal int Depth => result.Depth;

    internal static CrystalDeclarativeFormula Compile(string name, string source, CrystalSavedFieldType type,
        Func<string, Operand> resolve) => new(source, new Parser(name, source, resolve).Compile(type));

    internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(1);
        return result.Value(scope, cancellationToken);
    }

    private sealed class Parser {
        private readonly CrystalFormulaTokens _tokens;
        private readonly Func<string, Operand> _resolve;
        private Token _current;

        internal Parser(string name, string source, Func<string, Operand> resolve) {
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
            if (Take(TokenKind.Word, "Switch")) return ReadSwitch();
            if (Take(TokenKind.Word, "If")) {
                var test = ReadComparison();
                Expect(TokenKind.Word, "Then");
                var positive = ReadValue(depth + 1);
                Expect(TokenKind.Word, "Else");
                var negative = ReadValue(depth + 1);
                Require(positive.Type == negative.Type, "The conditional branches have different types.");
                return new Operand(positive.Type, test.Operand.RequiresDetailRows || positive.RequiresDetailRows || negative.RequiresDetailRows,
                    (scope, token) => test.Evaluate(scope, token) switch {
                        true => positive.Value(scope, token),
                        false => negative.Value(scope, token),
                        null => null
                    }, 1 + Math.Max(test.Operand.Depth, Math.Max(positive.Depth, negative.Depth)));
            }
            if (_current.Kind == TokenKind.Field) return ReadReference();
            string text = Read(TokenKind.String);
            return new Operand(CrystalSavedFieldType.String, false, (_, _) => text);
        }

        private Operand ReadSwitch() {
            Expect(TokenKind.Symbol, "(");
            var cases = new List<(Comparison Test, string Text)>();
            while (!Take(TokenKind.Word, "True")) {
                var test = ReadComparison();
                Expect(TokenKind.Symbol, ",");
                cases.Add((test, Read(TokenKind.String)));
                Expect(TokenKind.Symbol, ",");
            }
            Expect(TokenKind.Symbol, ",");
            string fallback = Read(TokenKind.String);
            Expect(TokenKind.Symbol, ")");
            return new Operand(CrystalSavedFieldType.String, cases.Any(item => item.Test.Operand.RequiresDetailRows),
                (scope, token) => {
                    foreach (var item in cases) {
                        switch (item.Test.Evaluate(scope, token)) {
                            case true: return item.Text;
                            case null: return null;
                        }
                    }
                    return fallback;
                }, 1 + (cases.Count == 0 ? 0 : cases.Max(item => item.Test.Operand.Depth)));
        }

        private Comparison ReadComparison() {
            var operand = ReadReference();
            bool notEqual = Take(TokenKind.Symbol, "<>");
            if (!notEqual) Expect(TokenKind.Symbol, "=");
            if (operand.Type == CrystalSavedFieldType.String) return new Comparison(operand, Read(TokenKind.String), notEqual);
            Require(operand.Type == CrystalSavedFieldType.Number, "A comparison requires a text or numeric operand.");
            bool negative = Take(TokenKind.Symbol, "-");
            string digits = Read(TokenKind.Integer);
            Require(int.TryParse(negative ? "-" + digits : digits, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture,
                out int number), "The numeric comparison literal exceeds the signed integer range.");
            return new Comparison(operand, (double)number, notEqual);
        }

        private Operand ReadReference() => _resolve(Read(TokenKind.Field));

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

    private sealed record Comparison(Operand Operand, object Literal, bool NotEqual) {
        internal bool? Evaluate(ReportScope scope, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            object? value = Operand.Value(scope, token);
            scope.SpendWork(value is string text ? text.Length + 1L : 1);
            return value is null ? null : Equals(value, Literal) != NotEqual;
        }
    }
}
