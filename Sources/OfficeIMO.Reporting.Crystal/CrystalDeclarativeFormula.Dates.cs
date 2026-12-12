using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private static bool IsDateType(CrystalSavedFieldType type) => type is CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime;

    internal static string? FormatMonth(object? value, ReportScope scope) =>
        value is DateTime date ? date.ToString(ReportExpressionDefinition.MonthText.Format, scope.GregorianCulture) : null;

    private sealed partial class Parser {
        private bool _usesCurrentDate;

        private Operand ReadDate(int depth, bool includeTime) {
            Expect(TokenKind.Symbol, "(");
            if (!includeTime && _current.Kind != TokenKind.Integer) {
                var value = ReadValue(depth + 1);
                Require(IsDateType(value.Type), "Date requires a Date or DateTime operand.");
                Expect(TokenKind.Symbol, ")");
                return new Operand(CrystalSavedFieldType.Date, value.RequiresDetailRows,
                    (scope, token) => value.Value(scope, token) is DateTime date ? date.Date : null,
                    1 + value.Depth, value.PrintUsage);
            }
            int year = ReadInteger();
            Expect(TokenKind.Symbol, ",");
            int month = ReadInteger();
            Expect(TokenKind.Symbol, ",");
            int day = ReadInteger();
            int hour = 0, minute = 0, second = 0;
            if (includeTime) {
                Expect(TokenKind.Symbol, ",");
                hour = ReadInteger();
                Expect(TokenKind.Symbol, ",");
                minute = ReadInteger();
                Expect(TokenKind.Symbol, ",");
                second = ReadInteger();
                Require(hour is >= 0 and <= 23 && minute is >= 0 and <= 59 && second is >= 0 and <= 59, "DateTime requires a valid time of day.");
            }
            Expect(TokenKind.Symbol, ")");
            Require(year is >= 100 and <= 9999 && month is >= 1 and <= 12
                && day >= 1 && day <= DateTime.DaysInMonth(year, month), "Date requires a valid calendar date.");
            return includeTime
                ? Constant(CrystalSavedFieldType.DateTime, new DateTime(year, month, day, hour, minute, second))
                : Constant(CrystalSavedFieldType.Date, new DateTime(year, month, day));
        }

        private Operand ReadCurrentDate() {
            _usesCurrentDate = true;
            return new Operand(CrystalSavedFieldType.Date, false, (scope, _) => scope.PrintDate?.Date
                ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", nameof(ReportRunOptions.PrintDate),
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

        private Operand ReadDateDifference(int depth) {
            Expect(TokenKind.Symbol, "(");
            Expect(TokenKind.String, "d");
            Expect(TokenKind.Symbol, ",");
            var start = ReadValue(depth + 1);
            Expect(TokenKind.Symbol, ",");
            var end = ReadValue(depth + 1);
            Expect(TokenKind.Symbol, ")");
            Require(IsDateType(start.Type) && IsDateType(end.Type), "DateDiff requires Date or DateTime operands.");
            return new Operand(CrystalSavedFieldType.Number, start.RequiresDetailRows || end.RequiresDetailRows,
                Evaluate, 1 + Math.Max(start.Depth, end.Depth), start.PrintUsage | end.PrintUsage, IsInteger: true);

            object? Evaluate(ReportScope scope, CancellationToken token) {
                token.ThrowIfCancellationRequested();
                scope.SpendWork(1);
                if (start.Value(scope, token) is not DateTime first || end.Value(scope, token) is not DateTime last) return null;
                return (double)(last.Date - first.Date).Days;
            }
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
