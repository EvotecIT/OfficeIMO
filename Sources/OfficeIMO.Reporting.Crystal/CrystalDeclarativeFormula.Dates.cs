using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private static bool IsDateType(CrystalSavedFieldType type) => type is CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime or CrystalSavedFieldType.Time;

    internal static string? FormatMonth(object? value, ReportScope scope) =>
        value is DateTime date ? date.ToString(ReportExpressionDefinition.MonthText.Format, scope.GregorianCulture) : null;

    private sealed partial class Parser {
        private bool _usesCurrentDate;

        private Operand ReadClock(string function) {
            _usesCurrentDate = true;
            var type = function switch {
                "CURRENTTIME" => CrystalSavedFieldType.Time,
                "CURRENTDATETIME" => CrystalSavedFieldType.DateTime,
                "TIMER" => CrystalSavedFieldType.Number,
                "NOW" => CrystalSavedFieldType.String,
                _ => CrystalSavedFieldType.Date
            };
            return new Operand(type, false, (scope, _) => {
                var time = PrintInstant(scope);
                if (type == CrystalSavedFieldType.Number) return time.TimeOfDay.TotalSeconds;
                if (type == CrystalSavedFieldType.String) return time.ToString("T", scope.Culture);
                return CalendarPart(time, type);
            }, Definition: type == CrystalSavedFieldType.Date ? new ReportExpressionDefinition.CurrentDate() : null);
        }

        private static DateTime PrintInstant(ReportScope scope) =>
            scope.PrintDate ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", nameof(ReportData.PrintDate),
                "Supply the print date to evaluate the Crystal date or time.");

        private static int? WeekConstant(string value) => value.ToUpperInvariant() switch {
            "CRSUNDAY" or "CRFIRSTJAN1" => 1,
            "CRMONDAY" or "CRFIRSTFOURDAYS" => 2,
            "CRTUESDAY" or "CRFIRSTFULLWEEK" => 3,
            "CRWEDNESDAY" => 4, "CRTHURSDAY" => 5, "CRFRIDAY" => 6, "CRSATURDAY" => 7,
            _ => null
        };

        private Operand ReadFormattedDate(Operand input) {
            Expect(TokenKind.Symbol, ",");
            string format = Read(TokenKind.String);
            string morning = "am", afternoon = "pm";
            if (Take(TokenKind.Symbol, ",")) {
                Require(input.Type != CrystalSavedFieldType.Date, "A day without a time has no meridiem.");
                morning = Read(TokenKind.String);
                if (Take(TokenKind.Symbol, ",")) afternoon = Read(TokenKind.String);
            }
            Expect(TokenKind.Symbol, ")");
            var parts = ParseCalendarFormat(format, input.Type);
            string name = _name;
            var text = Call(CrystalSavedFieldType.String, [input], (values, scope, token) => {
                var value = (DateTime)values[0];
                var output = new System.Text.StringBuilder();
                foreach (var part in parts) {
                    token.ThrowIfCancellationRequested();
                    string text = part.Literal ? part.Value : part.Value switch {
                        "t" or "tt" => Meridiem(value.Hour < 12 ? morning : afternoon, part.Value == "t"),
                        _ => value.ToString(part.Value.Length == 1 ? "%" + part.Value : part.Value, scope.GregorianCulture)
                    };
                    if (text.Length > MaxCharacters - output.Length) throw StringTooLong(name);
                    scope.SpendWork(1L + text.Length);
                    output.Append(text);
                }
                return output.ToString();
            });
            return format == ReportExpressionDefinition.MonthText.Format && input.Definition is { } definition
                ? text with { Definition = new ReportExpressionDefinition.MonthText(definition) } : text;

            string Meridiem(string label, bool initial) => !initial || label.Length == 0 ? label
                : Slice(label, 0, char.IsSurrogatePair(label, 0) ? 2 : 1, name);
        }

        // Compile the supplied tokens, never pass arbitrary report text through to
        // a host format string. In particular M and m have different meanings.
        private (string Value, bool Literal)[] ParseCalendarFormat(string format, CrystalSavedFieldType type) {
            const string diagnostic = "The ToText date format has an invalid or unsupported component.";
            Require(format.Length is > 0 and <= 256, diagnostic);
            var parts = new List<(string, bool)>();
            int position = 0;
            while (position < format.Length) {
                int start = position;
                char code = format[position++];
                if (code == '\'') {
                    int end = format.IndexOf('\'', position);
                    Require(end >= 0, diagnostic);
                    parts.Add((format.Substring(position, end - position), true));
                    position = end + 1;
                    continue;
                }
                while (position < format.Length && format[position] == code) position++;
                string part = format.Substring(start, position - start);
                if (code is 'y' or 'M' or 'd') {
                    Require(type != CrystalSavedFieldType.Time &&
                        (code == 'y' ? part.Length is 2 or 4 : part.Length <= 4), diagnostic);
                } else if (code is 'h' or 'H' or 'm' or 's' or 't') {
                    Require(type != CrystalSavedFieldType.Date && part.Length <= 2, diagnostic);
                } else {
                    parts.Add((part, true));
                    continue;
                }
                parts.Add((part, false));
            }
            return parts.ToArray();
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
