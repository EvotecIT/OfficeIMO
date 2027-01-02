using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadCrystalSelect(int depth) {
            Require(depth < 16, "The Select expression exceeds the conditional nesting limit.");
            var selector = ReadValue(depth + 1);
            if (selector.Type == CrystalSavedFieldType.Currency) selector = CurrencyOperand(selector);
            Require(selector.Type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency or CrystalSavedFieldType.String,
                "The Select condition requires a text or numeric value.");
            var cases = new List<CaseArm>();
            Expect(TokenKind.Word, "Case");
            do {
                var matches = ReadCaseMatches(selector.Type, depth + 1);
                Expect(TokenKind.Symbol, ":");
                var result = ReadValue(depth + 1);
                Require(cases.Count == 0 || cases[0].Result.Type == result.Type, "Select results must have one type.");
                cases.Add(new CaseArm(matches, result));
            } while (Take(TokenKind.Word, "Case"));
            Operand fallback;
            if (Take(TokenKind.Word, "Default")) {
                Expect(TokenKind.Symbol, ":");
                fallback = ReadValue(depth + 1);
                Require(fallback.Type == cases[0].Result.Type, "The Select default has a different type.");
            } else {
                fallback = DefaultConditionalResult(cases[0].Result.Type);
            }
            if (depth == 0 && Take(TokenKind.Symbol, ";"))
                Require(_current.Kind == TokenKind.End, "Additional statements after Select are unsupported.");
            return SelectCase(selector, cases, fallback);
        }

        private IReadOnlyList<CaseMatch> ReadCaseMatches(CrystalSavedFieldType selectorType, int depth) {
            var alternatives = new List<CaseMatch>();
            do {
                bool explicitOperator = _basicSyntax && Take(TokenKind.Word, "Is");
                string comparison = explicitOperator ? Read(TokenKind.Symbol) : "=";
                var value = ReadValue(depth);
                Operand? upper = null;
                if (!explicitOperator && Take(TokenKind.Word, "To")) {
                    comparison = ">=";
                    upper = ReadValue(depth);
                }
                if (selectorType == CrystalSavedFieldType.Currency) {
                    value = CurrencyOperand(value);
                    if (upper is not null) upper = CurrencyOperand(upper);
                }
                Require(value.Type == selectorType && (upper is null || upper.Type == selectorType),
                    "The Select Case comparison operands have different types.");
                alternatives.Add(new CaseMatch(value, ComparisonOperator(selectorType, comparison), upper));
            } while (Take(TokenKind.Symbol, ","));
            return alternatives;
        }

        private static Operand SelectCase(Operand selector, IReadOnlyList<CaseArm> cases, Operand fallback) {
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

            static IEnumerable<Operand> Operands(CaseMatch match) {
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

        private sealed record CaseArm(IReadOnlyList<CaseMatch> Matches, Operand Result);
        private sealed record CaseMatch(Operand Value, ReportComparisonOperator Operator, Operand? UpperBound);
    }
}
