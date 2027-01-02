using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand SecurityFunction(string function, Operand[] inputs) {
            bool dateOnly = function is "DAYS360" or "YEARFRAC";
            bool atMaturity = function is "PRICEMAT" or "YIELDMAT";
            bool treasury = function is "TBILLEQ" or "TBILLPRICE" or "TBILLYIELD";
            int required = dateOnly ? 2 : treasury ? 3 : atMaturity ? 5 : 4;
            int dates = atMaturity ? 3 : 2;
            Require(inputs.Length == required || (!treasury && inputs.Length == required + 1),
                "Incorrect number of date or security arguments.");
            for (int i = 0; i < dates; i++) FinancialDate(inputs[i]);
            for (int i = dates; i < required; i++) inputs[i] = FinancialNumber(inputs[i]);
            if (inputs.Length > required) {
                if (function == "DAYS360") Require(inputs[2].Type == FieldType.Boolean, "Days360 requires a Boolean method.");
                else IntegerArgument(inputs[required], 0, 4);
            }
            string name = _name;
            var result = Call(FieldType.Number, inputs, (args, _, _) => {
                var start = ((DateTime)args[0]).Date;
                var end = ((DateTime)args[1]).Date;
                if (function == "DAYS360") return (double)Days360(start, end, args.Length > 2 && (bool)args[2]);
                int basis = args.Length == required ? 0 : Integer(args[required], 0, 4, name);
                if (function == "YEARFRAC") return YearFraction(start, end, basis);
                if (end <= start) throw OutOfRange(name);
                double first = (double)args[dates];
                if (first <= 0) throw OutOfRange(name);
                if (treasury) {
                    int days = (end - start).Days;
                    if (days > 365) throw OutOfRange(name);
                    if (function == "TBILLYIELD") return (100 - first) / first * 360 / days;
                    double discount = 360 - first * days;
                    if (discount <= 0) throw OutOfRange(name);
                    return function == "TBILLEQ" ? 365 * first / discount : 100 * discount / 360;
                }
                double second = (double)args[dates + 1];
                double years = YearFraction(start, end, basis);
                if (second <= 0 || years <= 0) throw OutOfRange(name);
                if (atMaturity) {
                    var issue = ((DateTime)args[2]).Date;
                    if (issue > start) throw OutOfRange(name);
                    double proceeds = 100 * (1 + first * YearFraction(issue, end, basis));
                    double accrued = 100 * first * YearFraction(issue, start, basis);
                    return function == "PRICEMAT" ? proceeds / (1 + second * years) - accrued
                        : (proceeds / (second + accrued) - 1) / years;
                }
                return function switch {
                    "ACCRINTM" => first * second * years,
                    "DISC" => (second - first) / second / years,
                    "INTRATE" or "YIELDDISC" => (second - first) / first / years,
                    "PRICEDISC" when first * years < 1 => second * (1 - first * years),
                    "RECEIVED" when second * years < 1 => first / (1 - second * years),
                    _ => throw OutOfRange(name)
                };
            }, integer: function == "DAYS360");
            return function is "ACCRINTM" or "PRICEDISC" or "PRICEMAT" or "RECEIVED" or "TBILLPRICE"
                ? Conversion("CCUR", [result]) : result;
        }

        private void FinancialDate(Operand date) =>
            Require(date.Type is FieldType.Date or FieldType.DateTime, "A Date or DateTime is required.");

        private static int Days360(DateTime start, DateTime end, bool european) {
            if (end < start) return -Days360(end, start, european);
            int first = Math.Min(30, start.Day);
            int last = end.Day;
            if (european) last = Math.Min(30, last);
            else {
                if (LastOfFebruary(start)) first = 30;
                if (first == 30 && (last == 31 || LastOfFebruary(end))) last = 30;
            }
            return (end.Year - start.Year) * 360 + (end.Month - start.Month) * 30 + last - first;

            static bool LastOfFebruary(DateTime value) =>
                value.Month == 2 && value.Day == DateTime.DaysInMonth(value.Year, 2);
        }

        private static double YearFraction(DateTime start, DateTime end, int basis) {
            if (end < start) return -YearFraction(end, start, basis);
            if (basis is 0 or 4) return Days360(start, end, basis == 4) / 360d;
            if (basis is 2 or 3) return (end - start).Days / (basis == 2 ? 360d : 365d);

            // Actual/actual apportions each partial year separately. Every intervening
            // calendar year contributes one, regardless of the interval's length.
            if (start.Year == end.Year) return (end - start).Days / YearLength(start);
            return (new DateTime(start.Year + 1, 1, 1) - start).Days / YearLength(start)
                + (end.Year - start.Year - 1) + (end.DayOfYear - 1) / YearLength(end);

            static double YearLength(DateTime date) => DateTime.IsLeapYear(date.Year) ? 366d : 365d;
        }
    }
}
