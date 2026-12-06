using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadNumberArgument(int depth) {
            Expect(TokenKind.Symbol, "(");
            var input = ReadValue(depth + 1);
            Expect(TokenKind.Symbol, ")");
            Require(input.Type == CrystalSavedFieldType.Number, "This numeric function requires a Number operand.");
            return input;
        }

        private Operand ReadNumberFunction(int depth, ReportNumberFunction function) {
            var input = ReadNumberArgument(depth);
            return new Operand(CrystalSavedFieldType.Number, input.RequiresDetailRows, Evaluate, 1 + input.Depth, input.PrintUsage,
                IsInteger: function == ReportNumberFunction.Truncate || input.IsInteger,
                Definition: input.Definition is { } value ? new ReportExpressionDefinition.NumberFunction(function, value) : null);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                if (input.Value(scope, token) is not double value) return null;
                if (function == ReportNumberFunction.Absolute) return Math.Abs(value);
                // Adding positive zero makes the integer zero display the same on all targets.
                return Math.Truncate(value) + 0d;
            }
        }
    }
}
