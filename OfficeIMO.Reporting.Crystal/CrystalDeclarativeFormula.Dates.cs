using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private static bool IsDateType(CrystalSavedFieldType type) => type is CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime;

    private sealed partial class Parser {
        private bool _usesCurrentDate;

        private Operand ReadDateLiteral() {
            Expect(TokenKind.Symbol, "(");
            int year = ReadInteger();
            Expect(TokenKind.Symbol, ",");
            int month = ReadInteger();
            Expect(TokenKind.Symbol, ",");
            int day = ReadInteger();
            Expect(TokenKind.Symbol, ")");
            Require(year is >= 100 and <= 9999 && month is >= 1 and <= 12
                && day >= 1 && day <= DateTime.DaysInMonth(year, month), "Date requires a valid calendar date.");
            return Constant(CrystalSavedFieldType.Date, new DateTime(year, month, day));
        }

        private Operand ReadCurrentDate() {
            _usesCurrentDate = true;
            return new Operand(CrystalSavedFieldType.Date, false, (scope, _) => scope.PrintDate?.Date
                ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", nameof(ReportRunOptions.PrintDate),
                    "Supply the print date to evaluate Crystal CurrentDate."), Definition: new ReportExpressionDefinition.CurrentDate());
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
    }
}
