using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal bool UsesGroupSummary => (PrintUsage & PrintFields.GroupSummary) != 0;
    internal bool UsesReportSummary => (PrintUsage & PrintFields.ReportSummary) != 0;

    private sealed partial class Parser {
        private Operand ReadScopedSummary(ReportSummaryOperation operation,
            Func<ReportSummaryOperation, string, string?, Operand> resolve, bool percentage) {
            Expect(TokenKind.Symbol, "(");
            string field = Read(TokenKind.Field);
            string? group = Take(TokenKind.Symbol, ",") ? Read(TokenKind.Field) : null;
            Expect(TokenKind.Symbol, ")");
            var numerator = resolve(operation, field, group);
            if (!percentage) return numerator;
            Require(group is not null && operation is ReportSummaryOperation.Sum or ReportSummaryOperation.Average
                or ReportSummaryOperation.Minimum or ReportSummaryOperation.Maximum or ReportSummaryOperation.Count
                or ReportSummaryOperation.DistinctCount, "Expected a grouped percentage summary.");
            var denominator = resolve(operation, field, null);
            if (numerator.Type == CrystalSavedFieldType.Currency) numerator = CurrencyNumber(numerator);
            if (denominator.Type == CrystalSavedFieldType.Currency) denominator = CurrencyNumber(denominator);
            // Keep the documented order of operations, including overflow and
            // division by zero, identical to the equivalent arithmetic formula.
            return NumberProduct([(IntegerConstant(100), false), (numerator, false), (denominator, true)]);
        }

        private Operand ReadMultiplicative(int depth) {
            var first = ReadPower(depth);
            if (!ReadOperator(out bool divide, out bool percent)) return first;
            var factors = new List<(Operand Value, bool Divide)> { (first, false) };
            do {
                var factor = ReadPower(depth);
                if (percent && factors.Any(item => item.Value.Type == CrystalSavedFieldType.Currency)) {
                    // The percentage divides the whole amount to its left.
                    first = CurrencyNumber(factors.Count == 1 ? first : CurrencyProduct([.. factors]));
                    factors.Clear();
                    factors.Add((first, false));
                }
                if (percent && factor.Type == CrystalSavedFieldType.Currency) factor = CurrencyNumber(factor);
                factors.Add((factor, divide));
                if (percent) factors.Add((IntegerConstant(100), false));
            } while (ReadOperator(out divide, out percent));
            if (_expectsNumber && factors.Count == 2 && first.Type == CrystalSavedFieldType.Currency
                && factors[1] is { Divide: true, Value.Type: CrystalSavedFieldType.Number }) {
                // A Number quotient uses the same checked conversion as a Number field alias.
                first = CurrencyNumber(first);
                factors[0] = (first, false);
            }
            return factors.Any(item => item.Value.Type == CrystalSavedFieldType.Currency) ? CurrencyProduct(factors) : NumberProduct(factors);

            Operand CurrencyProduct(List<(Operand Value, bool Divide)> factors) {
                Require(factors.Count(item => item.Value.Type == CrystalSavedFieldType.Currency) == 1
                    && factors.All(item => !item.Divide && (item.Value.Type == CrystalSavedFieldType.Currency ||
                        item.Value is { Type: CrystalSavedFieldType.Number, IsInteger: true })),
                    "Currency products require one Currency amount and whole-number multipliers.");
                return CurrencyArithmetic(factors, product: true);
            }

            bool ReadOperator(out bool divide, out bool percent) {
                percent = !_basicSyntax && Take(TokenKind.Symbol, "%");
                divide = percent || Take(TokenKind.Symbol, "/");
                return divide || Take(TokenKind.Symbol, "*");
            }
        }

        private Operand NumberProduct(List<(Operand Value, bool Divide)> factors) {
            var first = factors[0].Value;
            Require(factors.All(item => item.Value.Type == CrystalSavedFieldType.Number),
                "Multiplication and division require Number operands.");
            string name = _name;
            ReportExpressionDefinition? definition = factors.All(item => item.Value.Definition is not null)
                ? new ReportExpressionDefinition.NumberProduct(factors.Select(item => (item.Value.Definition!, item.Divide)).ToArray())
                : null;
            // Preserve the editable scale projection when the typed product has constant factors.
            if (factors.Count == 3 && first.Definition is ReportExpressionDefinition.FormulaNumberField field
                && !factors[1].Divide && factors[2].Divide && NumericLiteral(factors[1].Value.Definition) is double multiplier
                && NumericLiteral(factors[2].Value.Definition) is double divisor) {
                Require(divisor != 0, "A scaled field requires a nonzero divisor.");
                definition = new ReportExpressionDefinition.ScaledNumber(field.Name, multiplier, divisor);
            }
            return new Operand(CrystalSavedFieldType.Number, factors.Any(item => item.Value.RequiresDetailRows), Evaluate,
                1 + factors.Max(item => item.Value.Depth),
                factors.Aggregate(PrintFields.None, (usage, item) => usage | item.Value.PrintUsage), Definition: definition);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                if (first.Value(scope, token) is not double result) return null;
                for (int i = 1; i < factors.Count; i++) {
                    token.ThrowIfCancellationRequested();
                    scope.SpendWork(1);
                    var factor = factors[i];
                    if (factor.Value.Value(scope, token) is not double number) return null;
                    if (factor.Divide && number == 0) {
                        throw new ReportException("CRYSTAL_FORMULA_DIVIDE_BY_ZERO", name, "The divisor must be nonzero.");
                    }
                    result = factor.Divide ? result / number : result * number;
                    if (double.IsInfinity(result) || double.IsNaN(result)) {
                        throw new ReportException("CRYSTAL_FORMULA_RANGE", name, "The arithmetic result must be finite.");
                    }
                }
                return result;
            }
        }
    }
}
