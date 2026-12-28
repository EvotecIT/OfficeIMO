namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateCouponDayCount(string function, int settlement, int prior, int next,
            int frequency, int basis, int offset, out FormulaArgumentValue result) {
            result = default;
            int first = _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred ? Math.Max(0, prior) : prior;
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
            if (_excelDocument.DateSystem == ExcelDateSystem.NineteenHundred) {
                // Serial 0 is day 0 of January 1900 in Excel, not the last day of December.
                if (first == 0) (firstDate, firstDay) = (new DateTime(1900, 1, 1), 0);
                if (settlement == 0) (date, day) = (new DateTime(1900, 1, 1), 0);
            }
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

        /// <summary>
        /// The actual days of the coupon period that COUPDAYS gives. Excel steps back from maturity one coupon at a time, so
        /// a day that a short month cuts stays cut, and also tries the month end when a step starts from one. The result
        /// can differ from the days between COUPPCD and COUPNCD.
        /// </summary>
        private int GetActualCouponPeriod(int settlement, int maturity, int months, int offset) {
            int end = maturity;
            while (true) {
                int monthEnd = GetEarlierCoupon(end, months, offset, keepMonthEnd: true);
                if (monthEnd <= settlement) return end - monthEnd;
                int sameDay = GetEarlierCoupon(end, months, offset, keepMonthEnd: false);
                if (sameDay <= settlement) return monthEnd - GetEarlierCoupon(monthEnd, months, offset, keepMonthEnd: true);
                end = sameDay;
            }
        }

        private int GetEarlierCoupon(int serial, int months, int offset, bool keepMonthEnd) {
            // Excel counts these steps from December 30, 1899 in the 1900 system, also before its fictitious February 29.
            bool uses1900Calendar = _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred;
            DateTime date = uses1900Calendar ? ExcelDateSystemConverter.FromOleAutomationSerial(serial)
                : ExcelDateSystemConverter.FromSerial(serial + offset, ExcelDateSystem.NineteenFour);
            DateTime month = new DateTime(date.Year, date.Month, 1).AddMonths(-months);
            int length = DateTime.DaysInMonth(month.Year, month.Month);
            int day = keepMonthEnd && IsMonthEnd(date) ? length : Math.Min(date.Day, length);
            double first = uses1900Calendar && month.Year < 1900 ? month.ToOADate() : ToExcelDateSerial(month);
            return (int)first + day - 1 - offset;
        }

        private static int CountCouponDays360(DateTime start, int startDay, DateTime end, int endDay) =>
            (end.Year - start.Year) * 360 + (end.Month - start.Month) * 30 + Math.Min(endDay, 30) - Math.Min(startDay, 30);
    }
}
