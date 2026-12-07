namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateCouponDayCount(string function, int settlement, int prior, int next,
            int frequency, int basis, int offset, out FormulaArgumentValue result) {
            result = default;
            int first = _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred ? Math.Max(0, prior) : prior;
            if (function == "COUPDAYS") {
                if (basis == 1) return false;
                result = FormulaArgumentValue.FromNumber((basis == 3 ? 365d : 360d) / frequency);
                return true;
            }

            bool elapsed = function == "COUPDAYBS";
            if (basis is 1 or 2 or 3) {
                result = FormulaArgumentValue.FromNumber(elapsed ? settlement - first : next - settlement);
                return true;
            }

            int calendarOffset = offset == 0 ? 0 : (int)ExcelDateSystemConverter.Date1904OffsetDays;
            if (!TryGetDateFromSerial(first + calendarOffset, out DateTime firstDate)
                || !TryGetDateFromSerial(settlement + calendarOffset, out DateTime date)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            int firstDay = GetFormulaCalendarDay(first + calendarOffset, firstDate);
            int day = GetFormulaCalendarDay(settlement + calendarOffset, date);
            if (basis == 4 && elapsed) {
                result = FormulaArgumentValue.FromNumber(CountCouponDays360(firstDate, firstDay, date, day));
                return true;
            }

            bool firstIsFebruaryEnd = IsLastDayOfFebruary(firstDate) && firstDay == firstDate.Day;
            bool settlementIsFebruaryEnd = IsLastDayOfFebruary(date) && day == date.Day;
            int startDay = firstIsFebruaryEnd ? 30 : Math.Min(firstDay, 30);
            int endDay = settlementIsFebruaryEnd && firstIsFebruaryEnd || day == 31 && startDay == 30 ? 30 : day;
            int accrued = (date.Year - firstDate.Year) * 360 + (date.Month - firstDate.Month) * 30 + endDay - startDay;
            if (elapsed) {
                result = FormulaArgumentValue.FromNumber(accrued);
                return true;
            }

            if (!TryGetDateFromSerial(next + calendarOffset, out DateTime nextDate)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            int nextDay = GetFormulaCalendarDay(next + calendarOffset, nextDate);
            if (basis == 4) {
                result = FormulaArgumentValue.FromNumber(CountCouponDays360(date, day, nextDate, nextDay));
                return true;
            }

            bool nextIsFebruaryEnd = IsLastDayOfFebruary(nextDate) && nextDay == nextDate.Day;
            int period = CountCouponDays360(firstDate, startDay, nextDate, nextIsFebruaryEnd ? 30 : nextDay);
            result = FormulaArgumentValue.FromNumber(period - accrued);
            return true;
        }

        private static int CountCouponDays360(DateTime start, int startDay, DateTime end, int endDay) =>
            (end.Year - start.Year) * 360 + (end.Month - start.Month) * 30 + Math.Min(endDay, 30) - Math.Min(startDay, 30);
    }
}
