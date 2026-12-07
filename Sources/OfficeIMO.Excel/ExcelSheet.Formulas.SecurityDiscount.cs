namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateSecurityDiscount(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 4 || tokens.Count > 5) return false;
            if (string.IsNullOrWhiteSpace(tokens[0]) || string.IsNullOrWhiteSpace(tokens[1])
                || string.IsNullOrWhiteSpace(tokens[2]) || string.IsNullOrWhiteSpace(tokens[3])) {
                result = FormulaArgumentValue.Error("#N/A");
                return true;
            }

            bool quotedSecurity = function is "PRICEDISC" or "YIELDDISC";
            double rawBasis = 0;
            if (quotedSecurity && (!TryReadSecurityBasis(tokens, 4, out rawBasis, out result) || result.IsError)) return result.IsError;
            if (!TryReadSecurityDate(tokens[0], out int settlement, out FormulaArgumentValue settlementError)
                || !TryReadSecurityDate(tokens[1], out int maturity, out FormulaArgumentValue maturityError)
                || !TryFinancialScalar(tokens[2], out double principal, out FormulaArgumentValue principalError, allowBoolean: false)
                || !TryFinancialScalar(tokens[3], out double quote, out FormulaArgumentValue quoteError, allowBoolean: false)) return false;
            result = settlementError.IsError ? settlementError : maturityError.IsError ? maturityError : principalError.IsError ? principalError : quoteError;
            if (result.IsError) return true;

            if (!quotedSecurity && (!TryReadSecurityBasis(tokens, 4, out rawBasis, out result) || result.IsError)) return result.IsError;

            if (principal <= 0 || quote <= 0 || rawBasis < 0 || rawBasis >= 5 || settlement >= maturity
                || !TryGetSecurityDayCount(settlement, maturity, (int)rawBasis, out int days, out double yearLength)) {
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }

            double value;
            if (function == "RECEIVED") {
                double outstanding = 1 - quote * days / yearLength;
                value = outstanding > 0 ? principal / outstanding : double.NaN;
            } else if (function == "PRICEDISC") {
                value = quote - quote * (principal * days / yearLength);
            } else {
                double rate = function switch {
                    "DISC" => 1 - principal / quote,
                    "YIELDDISC" => (quote - principal) / principal,
                    _ => quote / principal - 1
                };
                value = rate * (yearLength / days);
            }
            result = IsFinite(value) ? FormulaArgumentValue.FromNumber(value) : FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private bool TryReadSecurityBasis(IReadOnlyList<string> tokens, int index, out double basis, out FormulaArgumentValue error) {
            basis = 0;
            error = default;
            return tokens.Count <= index || string.IsNullOrWhiteSpace(tokens[index])
                || TryFinancialScalar(tokens[index], out basis, out error, allowBoolean: false);
        }

        private bool TryReadSecurityDate(string token, out int serial, out FormulaArgumentValue error) {
            if (!TryReadFormulaDateArgument(token, out serial, out error) || error.IsError) return error.IsError;
            // Excel applies the 1904 adjustment a second time to inline numeric or calendar date text.
            if (_excelDocument.DateSystem == ExcelDateSystem.NineteenFour
                && ExcelFormulaExpressionParser.TryParseTextLiteral(token.Trim(), out _))
                serial -= (int)ExcelDateSystemConverter.Date1904OffsetDays;
            return true;
        }

        private bool TryGetSecurityDayCount(int settlement, int maturity, int basis, out int days, out double yearLength) {
            days = maturity - settlement;
            yearLength = basis == 3 ? 365 : 360;
            if (basis == 2 || basis == 3) return true;

            // For bases that depend on the calendar, Excel applies the epoch offset to the 1904 serial again.
            // This changes month/day near Gregorian century boundaries and enforces the shifted calendar limit.
            int offset = _excelDocument.DateSystem == ExcelDateSystem.NineteenFour ? (int)ExcelDateSystemConverter.Date1904OffsetDays : 0;
            if (!TryGetDateFromSerial(settlement + offset, out DateTime start)
                || !TryGetDateFromSerial(maturity + offset, out DateTime end)) return false;
            if (basis == 1) {
                yearLength = GetSecurityActualYearLength(start, end);
                return true;
            }

            int startDay = GetFormulaCalendarDay(settlement, start);
            int endDay = GetFormulaCalendarDay(maturity, end);
            if (basis == 4) {
                endDay = Math.Min(endDay, 30);
            } else {
                if (endDay == 31 && startDay >= 30) endDay = 30;
                if (start.Month == 2 && startDay == DateTime.DaysInMonth(start.Year, 2)) {
                    startDay = 30;
                    if (end.Month == 2 && endDay == DateTime.DaysInMonth(end.Year, 2)) endDay = 30;
                }
            }
            days = (end.Year - start.Year) * 360 + (end.Month - start.Month) * 30 + endDay - Math.Min(startDay, 30);
            return true;
        }

        private static double GetSecurityActualYearLength(DateTime start, DateTime end) {
            if (start.Year == end.Year) return DateTime.IsLeapYear(start.Year) ? 366 : 365;
            if (end <= start.AddYears(1)) {
                bool includesLeapDay = DateTime.IsLeapYear(start.Year) && start <= new DateTime(start.Year, 2, 29)
                    || DateTime.IsLeapYear(end.Year) && end >= new DateTime(end.Year, 2, 29);
                return includesLeapDay ? 366 : 365;
            }
            int years = end.Year - start.Year + 1;
            return 365 + (double)(CountSecurityLeapYears(end.Year) - CountSecurityLeapYears(start.Year - 1)) / years;
        }

        private static int CountSecurityLeapYears(int endYear) => endYear / 4 - endYear / 100 + endYear / 400;
    }
}
