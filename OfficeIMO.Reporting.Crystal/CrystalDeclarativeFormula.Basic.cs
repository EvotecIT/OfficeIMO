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
            ExpectBasicSeparator();
            Expect(TokenKind.Word, "Case");
            var cases = new List<BasicCase>();
            while (!Take(TokenKind.Word, "Else")) {
                var matches = ReadBasicCase(selector.Type, depth);
                ExpectBasicSeparator();
                cases.Add(new BasicCase(matches, ReadBasicResult(type, depth)));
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

        private IReadOnlyList<BasicMatch> ReadBasicCase(CrystalSavedFieldType selectorType, int depth) {
            var alternatives = new List<BasicMatch>();
            do {
                bool explicitOperator = Take(TokenKind.Word, "Is");
                string comparison = explicitOperator ? Read(TokenKind.Symbol) : "=";
                var value = ReadValue(depth);
                Operand? upper = null;
                if (!explicitOperator && Take(TokenKind.Word, "To")) {
                    comparison = ">=";
                    upper = ReadValue(depth);
                }
                Require(value.Type == selectorType && (upper is null || upper.Type == selectorType),
                    "The Select Case comparison operands have different types.");
                alternatives.Add(new BasicMatch(value, ComparisonOperator(selectorType, comparison), upper));
            } while (Take(TokenKind.Symbol, ","));
            return alternatives;
        }

        private static Operand SelectCase(Operand selector, IReadOnlyList<BasicCase> cases, Operand fallback) {
            var inputs = cases.SelectMany(arm => arm.Matches.SelectMany(Operands).Append(arm.Result)).Append(fallback).Append(selector).ToArray();
            ReportExpressionDefinition? definition = inputs.All(input => input.Definition is not null)
                && fallback.Type is CrystalSavedFieldType.String or CrystalSavedFieldType.Number or CrystalSavedFieldType.Boolean
                ? new ReportExpressionDefinition.SelectCase(selector.Definition!, ComparisonKind(selector.Type), cases.Select(arm =>
                    new ReportExpressionDefinition.SelectArm(arm.Matches.Select(match => new ReportExpressionDefinition.SelectMatch(
                        match.Value.Definition!, match.Operator, match.UpperBound?.Definition)).ToArray(), arm.Result.Definition!)).ToArray(),
                    fallback.Definition!, ComparisonKind(fallback.Type))
                : null;
            return new Operand(fallback.Type, inputs.Any(input => input.RequiresDetailRows), Evaluate,
                1 + inputs.Max(input => input.Depth), inputs.Aggregate(PrintFields.None, (usage, input) => usage | input.PrintUsage),
                IsInteger: fallback.IsInteger && cases.All(arm => arm.Result.IsInteger), Definition: definition);

            static IEnumerable<Operand> Operands(BasicMatch match) {
                yield return match.Value;
                if (match.UpperBound is { } upper) yield return upper;
            }

            object? Evaluate(ReportScope scope, CancellationToken token) {
                if (selector.Value(scope, token) is not { } selected) return null;
                foreach (var arm in cases) {
                    foreach (var match in arm.Matches) {
                        bool? matches = EvaluateComparison(selected, match.Value, match.Operator, scope, token);
                        if (matches == true && match.UpperBound is { } upper) {
                            matches = EvaluateComparison(selected, upper, ReportComparisonOperator.LessThanOrEqual, scope, token);
                        }
                        if (matches is null) return null;
                        if (matches == true) return arm.Result.Value(scope, token);
                    }
                }
                return fallback.Value(scope, token);
            }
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

        private sealed record BasicCase(IReadOnlyList<BasicMatch> Matches, Operand Result);
        private sealed record BasicMatch(Operand Value, ReportComparisonOperator Operator, Operand? UpperBound);
    }
}
