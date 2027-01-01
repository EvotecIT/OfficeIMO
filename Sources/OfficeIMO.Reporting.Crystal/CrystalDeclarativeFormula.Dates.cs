using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private static bool IsDateType(CrystalSavedFieldType type) => type is CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime or CrystalSavedFieldType.Time;

    internal static string? FormatMonth(object? value, ReportScope scope) =>
        value is DateTime date ? date.ToString(ReportExpressionDefinition.MonthText.Format, scope.GregorianCulture) : null;

    private sealed partial class Parser {
        private bool _usesCurrentDate;

        private Operand ReadCurrentDate() {
            _usesCurrentDate = true;
            return new Operand(CrystalSavedFieldType.Date, false, (scope, _) => scope.PrintDate?.Date
                ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", nameof(ReportData.PrintDate),
                    "Supply the print date to evaluate Crystal CurrentDate."), Definition: new ReportExpressionDefinition.CurrentDate());
        }

        private Operand ReadFormattedDate(Operand input) {
            Expect(TokenKind.Symbol, ",");
            if (_allowVersionFourteenFunctions && input.Type == CrystalSavedFieldType.Date && _current.Kind == TokenKind.String
                && _current.Text == "yyyy-MM-dd") {
                Advance();
                Expect(TokenKind.Symbol, ")");
                return new Operand(CrystalSavedFieldType.String, input.RequiresDetailRows,
                    (scope, token) => input.Value(scope, token) is DateTime value
                        ? value.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture) : null,
                    input.Depth + 1, input.PrintUsage);
            }
            Require(_current.Kind == TokenKind.String && _current.Text == ReportExpressionDefinition.MonthText.Format,
                "The ToText date format requires the qualified month and year mask.");
            Advance();
            Expect(TokenKind.Symbol, ")");
            return new Operand(CrystalSavedFieldType.String, input.RequiresDetailRows,
                (scope, token) => FormatMonth(input.Value(scope, token), scope), 1 + input.Depth, input.PrintUsage,
                Definition: input.Definition is { } operand ? new ReportExpressionDefinition.MonthText(operand) : null);
        }

        private Operand SubtractCalendarDates(Operand left, Operand right) {
            Require(right.Type == CrystalSavedFieldType.Date, "Date subtraction requires two calendar Date operands.");
            return new Operand(CrystalSavedFieldType.Number, left.RequiresDetailRows || right.RequiresDetailRows,
                Evaluate, 1 + Math.Max(left.Depth, right.Depth), left.PrintUsage | right.PrintUsage, IsInteger: true,
                Definition: left.Definition is { } first && right.Definition is { } second
                    ? new ReportExpressionDefinition.DateDayDifference(first, second) : null);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                return left.Value(scope, token) is DateTime last && right.Value(scope, token) is DateTime first
                    ? (double)(last.Date - first.Date).Days : null;
            }
        }
    }
}
