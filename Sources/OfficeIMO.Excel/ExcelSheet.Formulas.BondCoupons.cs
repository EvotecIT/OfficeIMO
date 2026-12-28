namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateBondCouponDate(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 3 || tokens.Count > 4) return false;
            if (string.IsNullOrWhiteSpace(tokens[0]) || string.IsNullOrWhiteSpace(tokens[1]) || string.IsNullOrWhiteSpace(tokens[2])) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }

            bool countCoupons = function == "COUPNUM";
            // Excel's previous and next coupon functions use a one-based 1904 calendar.
            bool shiftedCalendar = !countCoupons && _excelDocument.DateSystem == ExcelDateSystem.NineteenFour;
            if (!TryReadCouponDate(tokens[0], shiftedCalendar, out int settlement, out result) || result.IsError) return result.IsError;
            if (!TryReadCouponDate(tokens[1], shiftedCalendar, out int maturity, out result) || result.IsError) return result.IsError;
            if (!TryFinancialScalar(tokens[2], out double frequency, out result, allowBoolean: false) || result.IsError) return result.IsError;
            frequency = Math.Truncate(frequency);
            if (settlement >= maturity || frequency is not (1 or 2 or 4)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }

            double basis = 0;
            if (tokens.Count == 4 && !string.IsNullOrWhiteSpace(tokens[3])) {
                if (!TryFinancialScalar(tokens[3], out basis, out result, allowBoolean: false) || result.IsError) return result.IsError;
                if (basis < 0 || basis >= 5) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
            }

            int offset = shiftedCalendar ? 1 : 0;
            if (!TryGetCouponDates(settlement, maturity, 12 / (int)frequency, offset, out int prior, out int next, out int count)) return false;
            bool uses1900Calendar = _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred;
            // The previous-date result has a zero floor in the 1900 system. A count requires a valid prior coupon.
            if (countCoupons && (prior < 0 || uses1900Calendar && prior == 0)) { result = FormulaArgumentValue.Error("#NUM!"); return true; }
            if (function == "COUPDAYS") {
                double period = (int)basis switch {
                    // A 1904 maturity on the last date Excel has leaves no calendar to step through.
                    1 => TryGetDateFromSerial(maturity + offset, out _)
                        ? GetActualCouponPeriod(settlement, maturity, 12 / (int)frequency, offset) : next - prior,
                    3 => 365d / frequency,
                    _ => 360d / frequency
                };
                result = FormulaArgumentValue.FromNumber(period);
                return true;
            }
            if (function is "COUPDAYBS" or "COUPDAYSNC")
                return TryEvaluateCouponDayCount(function, settlement, prior, next, (int)frequency, (int)basis, offset, out result);
            if (uses1900Calendar) prior = Math.Max(0, prior);
            result = FormulaArgumentValue.FromNumber(countCoupons ? count : function == "COUPNCD" ? next : prior);
            return true;
        }

        private bool TryReadCouponDate(string token, bool shiftedCalendar, out int serial, out FormulaArgumentValue error) {
            serial = 0;
            error = default;
            if (!TryResolveFormulaValueArgument(token, out FormulaArgumentValue value) || value.IsUnevaluatedFormulaCache) return false;
            if (value.IsError) { error = value; return true; }
            if (!value.HasValue) return true;
            if (!TryCoerceNetworkDay(value, out double raw)) { error = FormulaArgumentValue.Error("#VALUE!"); return true; }
            // Excel applies a second epoch conversion to inline text dates on this path.
            if (shiftedCalendar && ExcelFormulaExpressionParser.TryParseTextLiteral(token.Trim(), out _))
                raw -= ExcelDateSystemConverter.Date1904OffsetDays;
            double whole = Math.Truncate(raw);
            if (raw < 0 || !TryGetDateFromSerial(whole, out _)) { error = FormulaArgumentValue.Error("#NUM!"); return true; }
            serial = (int)whole;
            return true;
        }

        private bool TryGetCouponDates(int settlement, int maturity, int monthsPerCoupon, int offset,
            out int prior, out int next, out int count) {
            prior = next = count = 0;
            if (!TryGetDateFromSerial(settlement + offset, out DateTime start)) return false;
            if (!TryGetDateFromSerial(maturity + offset, out DateTime end)) {
                if (offset == 0) return false;
                prior = -(int)ExcelDateSystemConverter.Date1904OffsetDays;
                next = maturity;
                return true;
            }

            int maturityDay = GetFormulaCalendarDay(maturity + offset, end);
            bool keepMonthEnd = maturityDay == GetFormulaMonthLength(end.Year, end.Month);
            var endMonth = new DateTime(end.Year, end.Month, 1);
            count = ((end.Year - start.Year) * 12 + end.Month - start.Month) / monthsPerCoupon;
            prior = count == 0 ? maturity : GetCouponDateSerial(endMonth, maturityDay, keepMonthEnd, count * monthsPerCoupon) - offset;
            if (prior > settlement) {
                count++;
                prior = GetCouponDateSerial(endMonth, maturityDay, keepMonthEnd, count * monthsPerCoupon) - offset;
            }
            next = count == 1 ? maturity : GetCouponDateSerial(endMonth, maturityDay, keepMonthEnd, (count - 1) * monthsPerCoupon) - offset;
            return true;
        }

        private int GetCouponDateSerial(DateTime endMonth, int maturityDay, bool keepMonthEnd, int monthsEarlier) {
            DateTime month = endMonth.AddMonths(-monthsEarlier);
            // Projected coupons use actual calendar month lengths even when a worksheet retains serial 60.
            int length = DateTime.DaysInMonth(month.Year, month.Month);
            int day = keepMonthEnd ? length : Math.Min(maturityDay, length);
            return (int)ToExcelDateSerial(month) + day - 1;
        }
    }
}
