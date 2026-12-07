namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private readonly record struct RegularBondCashFlows(int Count, int Frequency, double Coupon, double Redemption,
            double AccruedFraction, double FirstPeriod);

        private bool TryEvaluateRegularBond(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            bool duration = function is "DURATION" or "MDURATION";
            bool solveYield = function == "YIELD";
            int required = duration ? 5 : 6;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < required || tokens.Count > required + 1) return false;
            for (int i = 0; i < required; i++) {
                if (string.IsNullOrWhiteSpace(tokens[i])) {
                    result = FormulaArgumentValue.Error("#N/A");
                    return true;
                }
            }

            bool uses1904Calendar = _excelDocument.DateSystem == ExcelDateSystem.NineteenFour;
            if (!TryReadCouponDate(tokens[0], uses1904Calendar, out int settlement, out result) || result.IsError) return result.IsError;
            if (!TryReadCouponDate(tokens[1], uses1904Calendar, out int maturity, out result) || result.IsError) return result.IsError;
            if (!TryFinancialScalar(tokens[2], out double rate, out result, allowBoolean: false) || result.IsError) return result.IsError;
            if (!TryFinancialScalar(tokens[3], out double priceOrYield, out result, allowBoolean: false) || result.IsError) return result.IsError;
            double redemption = 100;
            if (!duration && (!TryFinancialScalar(tokens[4], out redemption, out result, allowBoolean: false) || result.IsError)) return result.IsError;
            if (!TryFinancialScalar(tokens[required - 1], out double frequency, out result, allowBoolean: false) || result.IsError) return result.IsError;
            double basis = 0;
            if (tokens.Count > required && !string.IsNullOrWhiteSpace(tokens[required])
                && (!TryFinancialScalar(tokens[required], out basis, out result, allowBoolean: false) || result.IsError)) return result.IsError;
            if (_formulaEvaluationDepthFrames is { Count: > 0 } frames && frames.Peek().UsedUnevaluatedFormulaCache) return false;

            frequency = Math.Truncate(frequency);
            if (settlement >= maturity || rate < 0 || (solveYield ? priceOrYield <= 0 : priceOrYield < 0) || redemption <= 0
                || frequency is not (1 or 2 or 4) || basis < 0 || basis >= 5) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            int periodFrequency = (int)frequency, dayBasis = (int)basis;
            // These bond formulas use the calendar after applying the 1904 offset to the serial again.
            int calendarOffset = uses1904Calendar ? (int)ExcelDateSystemConverter.Date1904OffsetDays : 0;
            if (!TryGetCouponDates(settlement, maturity, 12 / periodFrequency, calendarOffset, out int prior, out int next, out int count)) return false;
            if (count < 1 || !uses1904Calendar && prior <= 0) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            if (!TryEvaluateCouponDayCount("COUPDAYBS", settlement, prior, next, periodFrequency, dayBasis, calendarOffset, out var accrued)
                || accrued.IsError) { result = accrued; return accrued.IsError; }

            bool singleYield = solveYield && count == 1;
            bool actualDays = dayBasis == 1 || singleYield && dayBasis is 2 or 3;
            double period = actualDays ? next - prior : (dayBasis == 3 ? 365d : 360d) / periodFrequency;
            double accruedFraction = accrued.Number!.Value / period;
            double firstPeriod = 1 - accruedFraction;
            if (singleYield && actualDays) {
                firstPeriod = (maturity - settlement) / period;
            } else if (singleYield && !uses1904Calendar
                && TryGetDateFromSerial(settlement, out DateTime start) && TryGetDateFromSerial(maturity, out DateTime end)) {
                int startDay = GetFormulaCalendarDay(settlement, start);
                bool startAtFebruaryEnd = dayBasis == 0 && startDay == start.Day && IsLastDayOfFebruary(start);
                startDay = startAtFebruaryEnd ? 30 : Math.Min(30, startDay);
                int endDay = GetFormulaCalendarDay(maturity, end);
                if (dayBasis == 4 || startDay == 30) endDay = Math.Min(30, endDay);
                firstPeriod = ((end.Year - start.Year) * 360 + (end.Month - start.Month) * 30 + endDay - startDay) / period;
            }
            var cashFlows = new RegularBondCashFlows(count, periodFrequency, (rate / frequency) * 100, redemption,
                accruedFraction, firstPeriod);
            double periodYield = priceOrYield / frequency;
            double calculated = function switch {
                "YIELD" => SolveRegularBondYield(cashFlows, priceOrYield),
                "PRICE" => GetRegularBondCleanPrice(cashFlows, periodYield),
                _ => GetRegularBondDuration(cashFlows, periodYield, modified: function == "MDURATION")
            };
            result = IsFinite(calculated) ? FormulaArgumentValue.FromNumber(calculated) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static double GetRegularBondCleanPrice(RegularBondCashFlows cashFlows, double periodYield) {
            double accrued = cashFlows.Coupon * cashFlows.AccruedFraction;
            if (cashFlows.Count == 1)
                return (cashFlows.Redemption + cashFlows.Coupon) / (1 + periodYield * cashFlows.FirstPeriod) - accrued;
            if (periodYield == 0) return cashFlows.Redemption + cashFlows.Coupon * cashFlows.Count - accrued;
            double basis = 1 + periodYield;
            double discount = 1 / basis;
            double amount = Math.Pow(basis, -cashFlows.FirstPeriod);
            double present = cashFlows.Redemption * Math.Pow(basis, -(cashFlows.FirstPeriod + cashFlows.Count - 1));
            if (cashFlows.Coupon == 0 || double.IsPositiveInfinity(present)) return present - accrued;
            for (int coupon = 0; coupon < cashFlows.Count; coupon++, amount *= discount) present += cashFlows.Coupon * amount;
            return present - accrued;
        }

        private static double SolveRegularBondYield(RegularBondCashFlows cashFlows, double price) {
            if (cashFlows.Count == 1) {
                double dirtyPrice = price + cashFlows.Coupon * cashFlows.AccruedFraction;
                double difference = cashFlows.Redemption + cashFlows.Coupon - dirtyPrice;
                return difference / dirtyPrice / cashFlows.FirstPeriod * cashFlows.Frequency;
            }
            double parPrice = GetRegularBondCleanPrice(cashFlows, 0);
            if (price == parPrice) return 0;
            double low = price > parPrice ? -1 : 0;
            double high = price > parPrice ? 0 : 1;
            for (int attempt = 0; attempt < 64 && GetRegularBondCleanPrice(cashFlows, high) > price; attempt++) high *= 2;
            if (GetRegularBondCleanPrice(cashFlows, high) > price) return double.NaN;
            // These fixed cash flows give a strictly decreasing price as yield grows.
            for (int attempt = 0; attempt < 100; attempt++) {
                double middle = low + (high - low) / 2;
                double actual = GetRegularBondCleanPrice(cashFlows, middle);
                if (actual == price || middle == low || middle == high) return middle * cashFlows.Frequency;
                if (actual > price) low = middle;
                else high = middle;
            }
            return (low + (high - low) / 2) * cashFlows.Frequency;
        }

        private static double GetRegularBondDuration(RegularBondCashFlows cashFlows, double periodYield, bool modified) {
            double discountBasis = 1 + periodYield;
            double lastPeriod = cashFlows.Count - 1 + cashFlows.FirstPeriod;
            double total = cashFlows.Redemption * Math.Pow(discountBasis, -(cashFlows.Count - 1));
            double weighted = total * lastPeriod;
            // The common fractional discount factor cancels from the weighted average.
            if (cashFlows.Coupon > 0) {
                double value = cashFlows.Coupon;
                for (int coupon = 0; coupon < cashFlows.Count; coupon++, value /= discountBasis) {
                    total += value;
                    weighted += value * (coupon + cashFlows.FirstPeriod);
                }
            }
            double duration = cashFlows.Coupon == 0 ? lastPeriod / cashFlows.Frequency : weighted / total / cashFlows.Frequency;
            return modified ? duration / discountBasis : duration;
        }
    }
}
