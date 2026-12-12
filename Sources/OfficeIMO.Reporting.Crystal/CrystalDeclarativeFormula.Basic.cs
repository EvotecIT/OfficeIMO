using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadBasicFormula(CrystalSavedFieldType type) {
            ReadBasicSeparators();
            var result = ReadBasicResult(type, 0);
            ReadBasicSeparators();
            return result;
        }

        private Operand ReadBasicResult(CrystalSavedFieldType type, int depth) {
            Require(depth < MaximumSyntaxDepth, "The formula exceeds the conditional nesting limit.");
            if (Take(TokenKind.Word, "If")) return ReadBasicIf(type, depth + 1);
            if (Take(TokenKind.Word, "Select")) return ReadBasicSelect(type, depth + 1);
            Take(TokenKind.Word, "Let");
            Expect(TokenKind.Word, "Formula");
            Expect(TokenKind.Symbol, "=");
            var operand = type == CrystalSavedFieldType.Boolean ? ReadBoolean(depth) : ReadValue(depth);
            Require(operand.Type == type, "The Basic Formula assignment differs from the declared result type.");
            return operand;
        }

        private Operand ReadBasicIf(CrystalSavedFieldType type, int depth) {
            var test = ReadCondition(depth);
            Expect(TokenKind.Word, "Then");
            if (_current is not { Kind: TokenKind.Separator, Text: "\n" }) {
                var positive = ReadBasicResult(type, depth);
                Expect(TokenKind.Word, "Else");
                return Conditional(test, positive, ReadBasicResult(type, depth));
            }

            var cases = new List<(Condition Test, Operand Value)>();
            while (true) {
                ExpectBasicSeparator();
                cases.Add((test, ReadBasicResult(type, depth)));
                ExpectBasicSeparator();
                if (!Take(TokenKind.Word, "ElseIf")) break;
                test = ReadCondition(depth);
                Expect(TokenKind.Word, "Then");
            }
            Expect(TokenKind.Word, "Else");
            ExpectBasicSeparator();
            var fallback = ReadBasicResult(type, depth);
            ExpectBasicSeparator();
            Expect(TokenKind.Word, "End");
            Expect(TokenKind.Word, "If");
            return BasicBranches(cases, fallback);
        }

        private Operand ReadBasicSelect(CrystalSavedFieldType type, int depth) {
            Expect(TokenKind.Word, "Case");
            var selector = ReadValue(depth);
            if (selector.Type == CrystalSavedFieldType.Currency) selector = CurrencyOperand(selector);
            ExpectBasicSeparator();
            Expect(TokenKind.Word, "Case");
            var cases = new List<CaseArm>();
            while (!Take(TokenKind.Word, "Else")) {
                var matches = ReadCaseMatches(selector.Type, depth);
                ExpectBasicSeparator();
                cases.Add(new CaseArm(matches, ReadBasicResult(type, depth)));
                ExpectBasicSeparator();
                Expect(TokenKind.Word, "Case");
            }
            ExpectBasicSeparator();
            var fallback = ReadBasicResult(type, depth);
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
