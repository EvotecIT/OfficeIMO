using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private static readonly HashSet<string> BasicReservedNames = new(StringComparer.OrdinalIgnoreCase) {
            "Formula", "Dim", "As", "String", "Double", "Number", "Integer", "Currency", "Boolean", "Time",
            "End", "ElseIf", "Is", "Let", "Rem", "Const", "Function", "Sub", "Return", "With", "Set"
        };

        private Operand ReadBasicFormula(CrystalSavedFieldType type) {
            ReadBasicSeparators();
            // A single local assigned on every branch and returned immediately can use
            // the same typed expression tree as a direct Formula assignment.
            string target = "Formula";
            if (Take(TokenKind.Word, "Dim")) {
                target = _current.Text;
                Require(_current.Kind == TokenKind.Word && char.IsLetter(target[0])
                    && !CrystalFormulaTokens.IsReservedVariableWord(target) && !BasicReservedNames.Contains(target),
                    "The Basic local requires a distinct variable name.");
                Advance();
                Expect(TokenKind.Word, "As");
                Require(type switch {
                    CrystalSavedFieldType.String => Take(TokenKind.Word, "String"),
                    CrystalSavedFieldType.Number => Take(TokenKind.Word, "Double"),
                    _ => false
                }, "The Basic local must have the same type as the formula.");
                ExpectBasicSeparator();
            }
            var result = ReadBasicResult(type, 0, target);
            if (target != "Formula") {
                ExpectBasicSeparator();
                Take(TokenKind.Word, "Let");
                Expect(TokenKind.Word, "Formula");
                Expect(TokenKind.Symbol, "=");
                Expect(TokenKind.Word, target);
            }
            ReadBasicSeparators();
            return result;
        }

        private Operand ReadBasicResult(CrystalSavedFieldType type, int depth, string target) {
            Require(depth < MaximumSyntaxDepth, "The formula exceeds the conditional nesting limit.");
            if (Take(TokenKind.Word, "If")) return ReadBasicIf(type, depth + 1, target);
            if (Take(TokenKind.Word, "Select")) return ReadBasicSelect(type, depth + 1, target);
            Take(TokenKind.Word, "Let");
            Expect(TokenKind.Word, target);
            Expect(TokenKind.Symbol, "=");
            var operand = type == CrystalSavedFieldType.Boolean ? ReadBoolean(depth) : ReadValue(depth);
            Require(operand.Type == type, "The Basic Formula assignment differs from the declared result type.");
            return operand;
        }

        private Operand ReadBasicIf(CrystalSavedFieldType type, int depth, string target) {
            var test = ReadCondition(depth);
            Expect(TokenKind.Word, "Then");
            if (_current is not { Kind: TokenKind.Separator, Text: "\n" }) {
                var positive = ReadBasicResult(type, depth, target);
                Expect(TokenKind.Word, "Else");
                return Conditional(test, positive, ReadBasicResult(type, depth, target));
            }

            var cases = new List<(Condition Test, Operand Value)>();
            while (true) {
                ExpectBasicSeparator();
                cases.Add((test, ReadBasicResult(type, depth, target)));
                ExpectBasicSeparator();
                if (!Take(TokenKind.Word, "ElseIf")) break;
                test = ReadCondition(depth);
                Expect(TokenKind.Word, "Then");
            }
            Expect(TokenKind.Word, "Else");
            ExpectBasicSeparator();
            var fallback = ReadBasicResult(type, depth, target);
            ExpectBasicSeparator();
            Expect(TokenKind.Word, "End");
            Expect(TokenKind.Word, "If");
            return BasicBranches(cases, fallback);
        }

        private Operand ReadBasicSelect(CrystalSavedFieldType type, int depth, string target) {
            Expect(TokenKind.Word, "Case");
            var selector = ReadValue(depth);
            if (selector.Type == CrystalSavedFieldType.Currency) selector = CurrencyOperand(selector);
            ExpectBasicSeparator();
            Expect(TokenKind.Word, "Case");
            var cases = new List<CaseArm>();
            while (!Take(TokenKind.Word, "Else")) {
                var matches = ReadCaseMatches(selector.Type, depth);
                ExpectBasicSeparator();
                cases.Add(new CaseArm(matches, ReadBasicResult(type, depth, target)));
                ExpectBasicSeparator();
                Expect(TokenKind.Word, "Case");
            }
            ExpectBasicSeparator();
            var fallback = ReadBasicResult(type, depth, target);
            ExpectBasicSeparator();
            Expect(TokenKind.Word, "End");
            Expect(TokenKind.Word, "Select");
            Require(cases.Count != 0, "Select Case requires a comparison.");
            return SelectCase(selector, cases, fallback);
        }

        private Operand BasicBranches(List<(Condition Test, Operand Value)> cases, Operand fallback) {
            for (int i = cases.Count - 1; i >= 0; i--) {
                fallback = Conditional(cases[i].Test, cases[i].Value, fallback);
                Require(fallback.Depth <= MaximumEvaluationDepth, "The formula exceeds the evaluation depth limit.");
            }
            return fallback;
        }

        private void ExpectBasicSeparator() {
            Require(_current.Kind == TokenKind.Separator, "The Basic formula requires a statement boundary.");
            ReadBasicSeparators();
        }

        private void ReadBasicSeparators() {
            while (_current.Kind == TokenKind.Separator) Advance();
        }
    }
}
