namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool IsOddSecurityFunction(string function) => function is "ACCRINT" or "ACCRINTM" or "AMORDEGRC" or "AMORLINC"
            or "ODDFPRICE" or "ODDFYIELD" or "ODDLPRICE" or "ODDLYIELD";

        private bool TryEvaluateOddSecurity(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            (int dates, int minimum, int maximum) = function switch {
                "ACCRINT" => (3, 6, 8),
                "ACCRINTM" => (2, 4, 5),
                "AMORDEGRC" or "AMORLINC" => (0, 6, 7),
                "ODDFPRICE" or "ODDFYIELD" => (4, 8, 9),
                _ => (3, 7, 8)
            };
            if (tokens.Count < minimum || tokens.Count > maximum) return false;
            if (function is "AMORDEGRC" or "AMORLINC") {
                // Asset depreciation reads the purchase and first-period dates in the second and third positions.
                if (!TryReadSecurityNumbers(tokens, 0, 1, out double[] cost, out result) || result.IsError) return result.IsError;
                if (!TryReadSecurityDates(tokens, 1, 2, out DateTime[] assetDates, out result) || result.IsError) return result.IsError;
                if (!TryReadSecurityNumbers(tokens, 3, tokens.Count - 3, out double[] rest, out result) || result.IsError) return result.IsError;
                result = EvaluateDepreciation(function == "AMORDEGRC", cost[0], assetDates[0], assetDates[1], rest);
                return true;
            }
            if (!TryReadSecurityDates(tokens, 0, dates, out DateTime[] values, out result) || result.IsError) return result.IsError;
            if (!TryReadSecurityNumbers(tokens, dates, tokens.Count - dates, out double[] numbers, out result, allowBooleanLast: function == "ACCRINT" && tokens.Count == 8)) return false;
            if (result.IsError) return true;
            switch (function) {
                case "ACCRINT":
                    if (!TryEvaluateAccruedInterest(values, numbers, out result)) return false;
                    return true;
                case "ACCRINTM":
                    result = EvaluateMaturityAccruedInterest(values[0], values[1], numbers);
                    return true;
                case "ODDFPRICE":
                case "ODDFYIELD":
                    result = EvaluateOddFirstPeriod(function == "ODDFYIELD", values, numbers);
                    return result.HasValue || result.IsError;
                default:
                    result = EvaluateOddLastPeriod(function == "ODDLYIELD", values, numbers);
                    return true;
            }
        }

        private bool TryReadSecurityDates(IReadOnlyList<string> tokens, int start, int count, out DateTime[] dates, out FormulaArgumentValue error) {
            dates = new DateTime[count];
            error = default;
            for (int index = 0; index < count; index++) {
                if (!TryReadCouponDate(tokens[start + index], shiftedCalendar: false, out int serial, out error)) return false;
                if (error.IsError) return true;
                if (!TryGetDateFromSerial(serial, out dates[index])) { error = FormulaArgumentValue.Error("#NUM!"); return true; }
            }
            return true;
        }

        private bool TryReadSecurityNumbers(IReadOnlyList<string> tokens, int start, int count, out double[] numbers,
            out FormulaArgumentValue error, bool allowBooleanLast = false) {
            numbers = new double[count];
            error = default;
            for (int index = 0; index < count; index++) {
                bool last = index == count - 1;
                if (allowBooleanLast && last && string.IsNullOrWhiteSpace(tokens[start + index])) { numbers[index] = 1; continue; }
                if (!TryFinancialScalar(tokens[start + index], out numbers[index], out error, allowBoolean: allowBooleanLast && last)) return false;
                if (error.IsError) return true;
            }
            return true;
        }

        private static bool TryReadSecurityFrequencyAndBasis(double[] numbers, int frequencyIndex, out int frequency, out int basis) {
            frequency = (int)Math.Truncate(Math.Max(-1, Math.Min(5, numbers[frequencyIndex])));
            double rawBasis = numbers.Length > frequencyIndex + 1 ? Math.Truncate(numbers[frequencyIndex + 1]) : 0;
            basis = (int)Math.Max(-1, Math.Min(5, rawBasis));
            return frequency is 1 or 2 or 4 && basis is >= 0 and <= 4;
        }

        private bool TryEvaluateAccruedInterest(DateTime[] dates, double[] numbers, out FormulaArgumentValue result) {
            result = FormulaArgumentValue.Error("#NUM!");
            DateTime issue = dates[0], first = dates[1], settlement = dates[2];
            double rate = numbers[0], par = numbers[1];
            bool fromIssue = numbers.Length < 5 || numbers[4] != 0;
            if (!TryReadSecurityFrequencyAndBasis(numbers, 2, out int frequency, out int basis) || rate <= 0 || par <= 0 || issue >= settlement) return true;
            int months = 12 / frequency;
            bool endOfMonth = IsMonthEnd(first);
            double fraction;
            int previous;
            if (fromIssue && settlement > first) {
                // Accrue from the last coupon before settlement, then add the coupon periods back to the issue date.
                previous = ((settlement.Year - first.Year) * 12 + settlement.Month - first.Month) / months;
                while (previous > 0 && CouponStep(first, previous, months, endOfMonth) >= settlement) previous--;
                while (CouponStep(first, previous + 1, months, endOfMonth) < settlement) previous++;
                int containing = CouponStep(first, previous + 1, months, endOfMonth) <= settlement ? previous + 1 : previous;
                double length = SecurityPeriodLength(CouponStep(first, containing, months, endOfMonth),
                    CouponStep(first, containing + 1, months, endOfMonth), basis, frequency);
                DateTime start = CouponStep(first, previous, months, endOfMonth);
                fraction = SecurityDays(issue > start ? issue : start, settlement, basis) / length;
            } else {
                previous = -1;
                DateTime start = CouponStep(first, -1, months, endOfMonth);
                // Excel's results for this calculation method before the first coupon period do not follow a documented rule.
                if (!fromIssue && settlement < start) { result = default; return false; }
                fraction = SecurityDays(issue > start ? issue : start, settlement, basis) / SecurityPeriodLength(start, first, basis, frequency);
                if (!fromIssue) {
                    result = FormulaArgumentValue.FromNumber(par * rate / frequency * fraction);
                    return true;
                }
            }

            for (int index = previous; ; index--) {
                DateTime end = CouponStep(first, index, months, endOfMonth);
                if (end <= issue) break;
                DateTime start = CouponStep(first, index - 1, months, endOfMonth);
                fraction += issue <= start ? 1 : SecurityDays(issue, end, basis) / AccrualPeriodLength(start, end, basis, frequency);
            }
            result = FormulaArgumentValue.FromNumber(par * rate / frequency * fraction);
            return true;
        }

        private static FormulaArgumentValue EvaluateMaturityAccruedInterest(DateTime issue, DateTime settlement, double[] numbers) {
            double rate = numbers[0], par = numbers[1];
            int basis = numbers.Length > 2 ? (int)Math.Max(-1, Math.Min(5, Math.Truncate(numbers[2]))) : 0;
            if (rate <= 0 || par <= 0 || basis is < 0 or > 4 || issue > settlement) return FormulaArgumentValue.Error("#NUM!");
            return FormulaArgumentValue.FromNumber(par * rate * SecurityYearFraction(issue, settlement, basis));
        }

        private static FormulaArgumentValue EvaluateDepreciation(bool declining, double cost, DateTime purchased, DateTime firstPeriod, double[] numbers) {
            double salvage = numbers[0], rate = numbers[2];
            double rawPeriod = Math.Truncate(numbers[1]);
            int basis = numbers.Length > 3 ? (int)Math.Max(-1, Math.Min(5, Math.Truncate(numbers[3]))) : 0;
            if (cost < 0 || salvage < 0 || salvage > cost || rawPeriod < 0 || rate <= 0 || basis is < 0 or > 4 or 2 || purchased > firstPeriod)
                return FormulaArgumentValue.Error("#NUM!");
            int period = (int)Math.Min(rawPeriod, int.MaxValue);
            double firstFraction = SecurityYearFraction(purchased, firstPeriod, basis);
            if (!declining) {
                double annual = cost * rate;
                double depreciable = cost - salvage;
                double depreciation = Math.Min(annual * firstFraction, depreciable);
                double remaining = depreciable - depreciation;
                for (int index = 1; index <= period; index++) {
                    depreciation = Math.Min(annual, Math.Max(remaining, 0));
                    if (depreciation == 0) break;
                    remaining -= depreciation;
                }
                return FormulaArgumentValue.FromNumber(depreciation);
            }

            double life = 1 / rate;
            double declineRate = rate * (life < 5 ? 1.5 : life <= 6 ? 2 : 2.5);
            int lifePeriods = (int)Math.Min(Math.Ceiling(life - 1e-9), int.MaxValue - 1);
            double first = RoundAwayFromZero(firstFraction * declineRate * cost);
            if (period == 0) return FormulaArgumentValue.FromNumber(first);
            double book = cost - first, amount = 0, half = 0;
            for (int index = 1; index <= period; index++) {
                // The last two periods of the asset's life share the remaining book value.
                if (book < salvage || index >= lifePeriods) amount = 0;
                else if (index >= lifePeriods - 2) {
                    if (half == 0) half = book * 0.5;
                    amount = half;
                } else amount = declineRate * book;
                if (amount == 0 && index > lifePeriods) break;
                book -= amount;
            }
            return FormulaArgumentValue.FromNumber(RoundAwayFromZero(amount));
        }

        private static FormulaArgumentValue EvaluateOddFirstPeriod(bool yield, DateTime[] dates, double[] numbers) {
            DateTime settlement = dates[0], maturity = dates[1], issue = dates[2], first = dates[3];
            double rate = numbers[0], target = numbers[1], redemption = numbers[2];
            FormulaArgumentValue error = FormulaArgumentValue.Error("#NUM!");
            if (!TryReadSecurityFrequencyAndBasis(numbers, 3, out int frequency, out int basis) || rate < 0 || redemption <= 0
                || (yield ? target <= 0 : target < 0) || !(maturity > first && first > settlement && settlement > issue)) return error;
            int months = 12 / frequency;
            bool endOfMonth = IsMonthEnd(first);
            int periods = 1;
            while (CouponStep(first, -periods, months, endOfMonth) > issue) periods++;
            // An issue date on a quasi-coupon date makes the first period regular rather than odd.
            if (CouponStep(first, -periods, months, endOfMonth) == issue) return error;
            // Excel's long odd first periods on the actual/360 and actual/365 bases do not follow the documented sums.
            if (periods > 1 && basis is 2 or 3) return default;

            double odd = 0, accrued = 0, toNext = 0, wholePeriods = 0;
            for (int index = periods; index >= 1; index--) {
                DateTime start = CouponStep(first, -index, months, endOfMonth);
                DateTime end = CouponStep(first, 1 - index, months, endOfMonth);
                DateTime from = issue > start ? issue : start;
                double length = SecurityPeriodLength(start, end, basis, frequency);
                odd += SecurityDays(from, end, basis) / length;
                if (start < settlement) accrued += SecurityDays(from, settlement < end ? settlement : end, basis) / length;
                if (settlement >= start && settlement < end) {
                    toNext = SecurityDays(settlement, end, basis) / length;
                    wholePeriods = index - 1;
                }
            }
            int coupons = 0;
            while (CouponStep(first, coupons + 1, months, endOfMonth) <= maturity && coupons < 100000) coupons++;
            double coupon = 100 * rate / frequency;
            double Price(double candidate) {
                double discount = 1 + candidate / frequency;
                double lead = wholePeriods + toNext;
                double price = redemption / Math.Pow(discount, coupons + lead) + coupon * odd / Math.Pow(discount, lead) - coupon * accrued;
                for (int index = 1; index <= coupons; index++) price += coupon / Math.Pow(discount, index + lead);
                return price;
            }
            if (!yield) {
                double price = Price(target);
                return IsFinite(price) ? FormulaArgumentValue.FromNumber(price) : error;
            }
            return TrySolveSecurityYield(Price, target, frequency, out double solved) ? FormulaArgumentValue.FromNumber(solved) : error;
        }

        private static FormulaArgumentValue EvaluateOddLastPeriod(bool yield, DateTime[] dates, double[] numbers) {
            DateTime settlement = dates[0], maturity = dates[1], last = dates[2];
            double rate = numbers[0], target = numbers[1], redemption = numbers[2];
            FormulaArgumentValue error = FormulaArgumentValue.Error("#NUM!");
            if (!TryReadSecurityFrequencyAndBasis(numbers, 3, out int frequency, out int basis) || rate < 0 || redemption <= 0
                || (yield ? target <= 0 : target < 0) || !(maturity > settlement && settlement > last)) return error;
            int months = 12 / frequency;
            bool endOfMonth = IsMonthEnd(last);
            double counted = 0, accrued = 0, remaining = 0;
            for (int index = 1; ; index++) {
                DateTime start = CouponStep(last, index - 1, months, endOfMonth);
                if (start >= maturity) break;
                DateTime end = CouponStep(last, index, months, endOfMonth);
                DateTime stop = end < maturity ? end : maturity;
                // Excel measures each quasi-coupon period of an odd last period in actual days on the actual-day bases.
                double length = basis is 0 or 4 ? 360d / frequency : (end - start).Days;
                counted += SecurityDays(start, stop, basis) / length;
                if (start < settlement) accrued += SecurityDays(start, settlement < stop ? settlement : stop, basis) / length;
                if (settlement < stop) remaining += SecurityDays(settlement > start ? settlement : start, stop, basis) / length;
            }
            double coupon = 100 * rate / frequency;
            double value = yield
                ? (redemption + coupon * counted - (target + coupon * accrued)) / (target + coupon * accrued) * frequency / remaining
                : (redemption + coupon * counted) / (1 + target / frequency * remaining) - coupon * accrued;
            return IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : error;
        }

        private static bool TrySolveSecurityYield(Func<double, double> price, double target, int frequency, out double yield) {
            // Price falls as the yield rises, so bracket the target and refine by bisection.
            double low = -frequency * 0.999999, high = 1;
            yield = 0;
            while (price(high) > target) {
                high *= 2;
                if (high > 1e10) return false;
            }
            if (!(price(low) >= target)) return false;
            for (int iteration = 0; iteration < 200 && high - low > 1e-15 * Math.Max(1, Math.Abs(high)); iteration++) {
                double middle = (low + high) / 2;
                if (price(middle) > target) low = middle;
                else high = middle;
            }
            yield = (low + high) / 2;
            return IsFinite(yield);
        }

        private static bool IsMonthEnd(DateTime date) => date.Day == DateTime.DaysInMonth(date.Year, date.Month);

        /// <summary>Returns the coupon date <paramref name="steps"/> periods from <paramref name="anchor"/>, keeping month ends.</summary>
        private static DateTime CouponStep(DateTime anchor, int steps, int months, bool endOfMonth) {
            int total = anchor.Year * 12 + anchor.Month - 1 + steps * months;
            if (total < 12) return DateTime.MinValue;
            if (total >= 10000 * 12) return DateTime.MaxValue.Date;
            int year = total / 12, month = total % 12 + 1;
            int length = DateTime.DaysInMonth(year, month);
            return new DateTime(year, month, endOfMonth ? length : Math.Min(anchor.Day, length));
        }

        private static double SecurityDays(DateTime start, DateTime end, int basis) => basis switch {
            0 => Days360Security(start, end, european: false),
            4 => Days360Security(start, end, european: true),
            _ => (end - start).Days
        };

        private static double SecurityPeriodLength(DateTime start, DateTime end, int basis, int frequency) =>
            basis == 1 ? (end - start).Days : (basis == 3 ? 365d : 360d) / frequency;

        // Accrual from the issue date into an earlier coupon period measures that period in its own day count.
        private static double AccrualPeriodLength(DateTime start, DateTime end, int basis, int frequency) =>
            basis is 0 or 4 ? Days360Security(start, end, basis == 4) : SecurityPeriodLength(start, end, basis, frequency);

        private static int Days360Security(DateTime start, DateTime end, bool european) {
            int startDay = start.Day, endDay = end.Day;
            if (european) {
                startDay = Math.Min(startDay, 30);
                endDay = Math.Min(endDay, 30);
            } else {
                bool startFebruaryEnd = IsLastDayOfFebruary(start);
                if (startFebruaryEnd && IsLastDayOfFebruary(end)) endDay = 30;
                if (startFebruaryEnd || startDay == 31) startDay = 30;
                if (endDay == 31 && startDay == 30) endDay = 30;
            }
            return (end.Year - start.Year) * 360 + (end.Month - start.Month) * 30 + endDay - startDay;
        }

        private static double SecurityYearFraction(DateTime start, DateTime end, int basis) {
            if (basis != 1) return SecurityDays(start, end, basis) / (basis == 3 ? 365d : 360d);
            double days = (end - start).Days;
            if (start.Year == end.Year) return days / DaysInYear(start.Year);
            if (end <= start.AddYears(1)) {
                bool spansLeapDay = DateTime.IsLeapYear(start.Year) && start <= new DateTime(start.Year, 2, 29)
                    || DateTime.IsLeapYear(end.Year) && end >= new DateTime(end.Year, 2, 29);
                return days / (spansLeapDay ? 366d : 365d);
            }
            double yearDays = 0;
            for (int year = start.Year; year <= end.Year; year++) yearDays += DaysInYear(year);
            return days / (yearDays / (end.Year - start.Year + 1));
        }

        private static double RoundAwayFromZero(double value) => Math.Round(value, MidpointRounding.AwayFromZero);
    }
}
