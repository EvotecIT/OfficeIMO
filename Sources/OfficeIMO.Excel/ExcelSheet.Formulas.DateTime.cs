using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateDateDifValue(string args, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(args);
            if (!TryEvaluateDateDif(tokens, out double number, out bool reversed)) {
                if (!reversed) return false;
                result = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            result = new FormulaArgumentValue(number, InvariantNumberText.Get(number));
            return true;
        }

        private bool TryEvaluateDateTimeFunction(string function, string args, out double result, out FormulaArgumentValue error) {
            error = default;
            result = 0;
            var tokens = SplitFormulaArguments(args);

            if (function is "TODAY" or "NOW") {
                if (tokens.Count != 0) return false;
                s_changingValuesRead++;
                DateTime localTime = _formulaCalculationContext?.LocalCalculationTime ?? DateTime.Now;
                result = ToExcelDateSerial(function == "TODAY" ? localTime.Date : localTime);
                return true;
            }

            if (function == "NETWORKDAYS") {
                return TryEvaluateNetworkDays(tokens, out result);
            }

            if (function == "WORKDAY" || function == "WORKDAY.INTL") {
                return TryEvaluateWorkday(function, SplitFormulaArguments(args, preserveEmpty: true), out result);
            }

            if (function == "DATEVALUE" || function == "TIMEVALUE") {
                return TryEvaluateDateTimeTextValue(function, tokens, out result);
            }

            if (function == "DATEDIF") {
                return TryEvaluateDateDif(tokens, out result);
            }

            if (function == "YEARFRAC") {
                return TryEvaluateYearFrac(tokens, out result, out error);
            }

            if (function == "DATE") {
                if (!TryEvaluateDateValue(args, out FormulaArgumentValue dateValue) || !dateValue.Number.HasValue) return false;
                result = dateValue.Number.Value;
                return true;
            }
            // These came from an add-in, which doesn't read an omitted argument as zero.
            if (function is "EDATE" or "EOMONTH" or "WEEKNUM" && tokens.Contains(string.Empty)
                || !TryResolveFormulaOrNumericArguments(tokens, out var numbers)) {
                return false;
            }
            double lastSerial = DateSerialLimit;
            if (numbers.Count > 0 && function is "YEAR" or "MONTH" or "DAY" or "HOUR" or "MINUTE" or "SECOND"
                    or "WEEKDAY" or "WEEKNUM" or "ISOWEEKNUM" or "EDATE" or "EOMONTH" or "DAYS"
                && (numbers[0] < 0d || numbers[0] >= lastSerial
                    || function == "DAYS" && numbers.Count > 1 && (numbers[1] < 0d || numbers[1] >= lastSerial))) {
                // No date exists before the workbook's first day or after December 31, 9999.
                error = FormulaArgumentValue.Error("#NUM!");
                return false;
            }
            if (function == "TIME") {
                if (numbers.Count != 3) {
                    return false;
                }

                double seconds = Math.Truncate(numbers[0]) * 3600d + Math.Truncate(numbers[1]) * 60d + Math.Truncate(numbers[2]);
                if (seconds < 0) return FailFormula("#NUM!");
                result = seconds % 86400d / 86400d;
                return true;
            }

            if (function == "EDATE" || function == "EOMONTH") {
                if (numbers.Count != 2 || !TryGetDateFromSerial(numbers[0], out DateTime startDate)) {
                    return false;
                }

                double months = Math.Truncate(numbers[1]);
                double targetMonth = startDate.Year * 12d + startDate.Month - 1 + months;
                if (targetMonth < 12d || targetMonth >= 120000d) return FailFormula("#NUM!");
                result = GetFormulaMonthShift(numbers[0], startDate, (int)months, function == "EOMONTH");
                return result >= 0d || FailFormula("#NUM!");
            }

            if (function == "DAYS") {
                if (numbers.Count != 2
                    || !TryGetDateFromSerial(numbers[0], out DateTime endDate)
                    || !TryGetDateFromSerial(numbers[1], out DateTime startDate)) {
                    return false;
                }

                result = Math.Floor(numbers[0]) - Math.Floor(numbers[1]);
                return true;
            }

            if (function == "DAYS360") {
                if (tokens.Count < 2
                    || tokens.Count > 3
                    || !TryEvaluateFormulaOrNumeric(tokens[0], out double startSerial)
                    || !TryEvaluateFormulaOrNumeric(tokens[1], out double endSerial)
                    || !TryGetDateFromSerial(startSerial, out DateTime startDate)
                    || !TryGetDateFromSerial(endSerial, out DateTime endDate)) {
                    return false;
                }

                bool europeanMethod = false;
                if (tokens.Count == 3 && !TryResolveBooleanArgument(tokens[2], out europeanMethod)) {
                    return false;
                }

                result = GetFormulaDays360(startSerial, startDate, endSerial, endDate, europeanMethod);
                return true;
            }

            if (function == "WEEKDAY") {
                if (numbers.Count < 1 || numbers.Count > 2
                    || !TryGetDateFromSerial(numbers[0], out DateTime date)) {
                    return false;
                }

                double returnType = numbers.Count == 2 ? Math.Truncate(numbers[1]) : 1d;
                int day = (int)GetFormulaWeekday(numbers[0]);
                if (returnType == 1) {
                    result = day + 1;
                    return true;
                }

                if (returnType == 2) {
                    result = day == 0 ? 7 : day;
                    return true;
                }

                if (returnType == 3) {
                    result = day == 0 ? 6 : day - 1;
                    return true;
                }

                // 11 to 17 number the days from Monday to Sunday as the first day.
                if (returnType < 11 || returnType > 17) return FailFormula("#NUM!");
                result = (day + 17 - returnType) % 7 + 1;
                return true;
            }

            if (function == "WEEKNUM" || function == "ISOWEEKNUM") {
                if (numbers.Count < 1
                    || numbers.Count > 2
                    || (function == "ISOWEEKNUM" && numbers.Count != 1)
                    || !TryGetDateFromSerial(numbers[0], out DateTime date)) {
                    return false;
                }

                if (function == "ISOWEEKNUM") {
                    result = GetIsoWeekNumber(date);
                    return true;
                }

                double system = numbers.Count == 2 ? Math.Truncate(numbers[1]) : 1d;
                int returnType = system >= 1d && system <= 21d ? (int)system : 0;
                if (!TryGetWeekStartDay(returnType, out DayOfWeek weekStart)) return FailFormula("#NUM!");
                return TryGetFormulaWeekNumber(numbers[0], date, weekStart, returnType == 21, out result);
            }

            if (numbers.Count != 1) {
                return false;
            }

            DateTime dateTime;
            try {
                dateTime = ExcelDateSystemConverter.FromSerial(numbers[0], _excelDocument.DateSystem);
            } catch (ArgumentException) {
                return false;
            }

            switch (function) {
                case "YEAR":
                    result = _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred && Math.Floor(numbers[0]) == 0d ? 1900 : dateTime.Year;
                    return true;
                case "MONTH":
                    result = _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred && Math.Floor(numbers[0]) == 0d ? 1 : dateTime.Month;
                    return true;
                case "DAY":
                    result = _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred && Math.Floor(numbers[0]) == 60d ? 29
                        : _excelDocument.DateSystem == ExcelDateSystem.NineteenHundred && Math.Floor(numbers[0]) == 0d ? 0 : dateTime.Day;
                    return true;
                case "HOUR":
                    result = GetFormulaTimePart(numbers[0], 3600d, 24d);
                    return true;
                case "MINUTE":
                    result = GetFormulaTimePart(numbers[0], 60d, 60d);
                    return true;
                case "SECOND":
                    result = GetFormulaTimePart(numbers[0], 1d, 60d);
                    return true;
                default:
                    return false;
            }
        }

        private bool TryResolveFormulaOrNumericArguments(IReadOnlyList<string> tokens, out List<double> numbers) {
            numbers = new List<double>();
            foreach (string token in tokens) {
                if (!TryEvaluateFormulaOrNumeric(token, out double value)) {
                    return false;
                }

                numbers.Add(value);
            }

            return true;
        }

        private bool TryEvaluateYearFrac(IReadOnlyList<string> tokens, out double result, out FormulaArgumentValue error) {
            result = 0;
            error = default;
            if (tokens.Count < 2
                || tokens.Count > 3
                || !TryEvaluateFormulaOrNumeric(tokens[0], out double startSerial)
                || !TryEvaluateFormulaOrNumeric(tokens[1], out double endSerial)
                || !TryGetDateFromSerial(startSerial, out DateTime startDate)
                || !TryGetDateFromSerial(endSerial, out DateTime endDate)) {
                return false;
            }

            if (endSerial < startSerial) {
                (startSerial, endSerial) = (endSerial, startSerial);
                (startDate, endDate) = (endDate, startDate);
            }

            double basis = 0;
            if (tokens.Count == 3 && tokens[2].Length != 0 && !TryEvaluateFormulaOrNumeric(tokens[2], out basis)) {
                return false;
            }

            switch (Math.Floor(basis)) {
                case 0:
                    result = Days360Us(startDate, endDate) / 360d;
                    return true;
                case 1:
                    // Days over the length of the year they span, or over the average length of the calendar years they touch.
                    result = SecurityYearFraction(startDate, endDate, 1);
                    if (_excelDocument.DateSystem == ExcelDateSystem.NineteenHundred && startSerial < 60d && endSerial >= 60d)
                        result += 1d / DaysInYear(1900);
                    return true;
                case 2:
                    result = (Math.Floor(endSerial) - Math.Floor(startSerial)) / 360d;
                    return true;
                case 3:
                    result = (Math.Floor(endSerial) - Math.Floor(startSerial)) / 365d;
                    return true;
                case 4:
                    result = GetFormulaYearFracEuropean(startDate, endDate) / 360d;
                    return true;
                default:
                    error = FormulaArgumentValue.Error("#NUM!");
                    return false;
            }
        }

        private static int Days360Us(DateTime startDate, DateTime endDate) {
            int startDay = startDate.Day;
            int endDay = endDate.Day;

            bool startsAtFebruaryEnd = IsLastDayOfFebruary(startDate);
            if (startsAtFebruaryEnd && IsLastDayOfFebruary(endDate)) endDay = 30;
            // An end on the 31st stays there after the last day of February, unlike in DAYS360.
            if (endDay == 31 && startDay >= 30) {
                endDay = 30;
            }

            if (startDay == 31 || startsAtFebruaryEnd) {
                startDay = 30;
            }

            return ((endDate.Year - startDate.Year) * 360)
                + ((endDate.Month - startDate.Month) * 30)
                + endDay - startDay;
        }

        private static bool TryGetWeekStartDay(int returnType, out DayOfWeek weekStart) {
            switch (returnType) {
                case 1:
                case 17:
                    weekStart = DayOfWeek.Sunday;
                    return true;
                case 2:
                case 11:
                case 21:
                    weekStart = DayOfWeek.Monday;
                    return true;
                case 12:
                    weekStart = DayOfWeek.Tuesday;
                    return true;
                case 13:
                    weekStart = DayOfWeek.Wednesday;
                    return true;
                case 14:
                    weekStart = DayOfWeek.Thursday;
                    return true;
                case 15:
                    weekStart = DayOfWeek.Friday;
                    return true;
                case 16:
                    weekStart = DayOfWeek.Saturday;
                    return true;
                default:
                    weekStart = DayOfWeek.Sunday;
                    return false;
            }
        }

        private static int GetIsoWeekNumber(DateTime date) {
            DayOfWeek day = CultureInfo.InvariantCulture.Calendar.GetDayOfWeek(date);
            if (day >= DayOfWeek.Monday && day <= DayOfWeek.Wednesday) {
                date = date.AddDays(3);
            }

            return CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(
                date,
                CalendarWeekRule.FirstFourDayWeek,
                DayOfWeek.Monday);
        }

        private static int GetDayOffset(DayOfWeek day, DayOfWeek weekStart) {
            int offset = (int)day - (int)weekStart;
            return offset < 0 ? offset + 7 : offset;
        }

        private static int DaysInYear(int year) {
            return DateTime.IsLeapYear(year) ? 366 : 365;
        }

        private static bool IsLastDayOfFebruary(DateTime date) {
            return date.Month == 2 && date.Day == DateTime.DaysInMonth(date.Year, 2);
        }

        private bool TryEvaluateDateDif(IReadOnlyList<string> tokens, out double result) =>
            TryEvaluateDateDif(tokens, out result, out _);

        private bool TryEvaluateDateDif(IReadOnlyList<string> tokens, out double result, out bool reversed) {
            result = 0;
            reversed = false;
            if (tokens.Count != 3
                || !TryEvaluateFormulaOrNumeric(tokens[0], out double startSerial)
                || !TryEvaluateFormulaOrNumeric(tokens[1], out double endSerial)) return false;
            reversed = Math.Floor(endSerial) < Math.Floor(startSerial);
            if (reversed
                || !TryGetDateFromSerial(startSerial, out DateTime startDate)
                || !TryGetDateFromSerial(endSerial, out DateTime endDate)
                || !TryResolveTextArgument(tokens[2], out string unit)) {
                return false;
            }

            switch (unit.ToUpperInvariant()) {
                case "D":
                    result = Math.Floor(endSerial) - Math.Floor(startSerial);
                    return true;
                case "M":
                    result = GetFormulaCompletedMonths(startSerial, startDate, endSerial, endDate);
                    return true;
                case "Y":
                    result = GetFormulaCompletedYears(startSerial, startDate, endSerial, endDate);
                    return true;
                case "YM":
                    result = GetFormulaCompletedMonths(startSerial, startDate, endSerial, endDate) % 12;
                    return true;
                case "YD":
                    result = GetFormulaAnniversaryDays(startSerial, startDate, endSerial, endDate);
                    return true;
                case "MD":
                    result = GetFormulaRemainingDays(startSerial, startDate, endSerial, endDate);
                    return true;
                default:
                    return FailFormula("#NUM!");
            }
        }

        private bool TryEvaluateDateTimeTextValue(string function, IReadOnlyList<string> tokens, out double result) {
            result = 0;
            if (tokens.Count != 1 || !TryResolveTextArgument(tokens[0], out string text)) {
                return false;
            }

            text = text.Trim();
            // Every date and time has a digit. Text that has one may be a date in the language of Excel.
            if (!text.Any(char.IsDigit)) return FailFormula("#VALUE!");

            if (function == "DATEVALUE") {
                if (!TryParseFormulaDateText(text, out DateTime date)) {
                    return false;
                }

                result = ToExcelDateSerial(date.Date);
                return true;
            }

            if (!TryParseFormulaTimeText(text, out TimeSpan time)) {
                return false;
            }

            result = time.TotalDays;
            return true;
        }

        private static bool TryParseFormulaDateText(string text, out DateTime date) {
            string[] exactFormats = {
                "yyyy-MM-dd",
                "yyyy-M-d",
                "yyyy/MM/dd",
                "yyyy/M/d",
                "MM/dd/yyyy",
                "M/d/yyyy",
                "dd-MMM-yyyy",
                "d-MMM-yyyy",
                "MMM d yyyy",
                "MMMM d yyyy"
            };

            return DateTime.TryParseExact(text, exactFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out date)
                || DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out date);
        }

        private static bool TryParseFormulaTimeText(string text, out TimeSpan time) {
            string[] exactFormats = {
                "H:mm",
                "HH:mm",
                "H:mm:ss",
                "HH:mm:ss",
                "h:mm tt",
                "hh:mm tt",
                "h:mm:ss tt",
                "hh:mm:ss tt"
            };

            if (DateTime.TryParseExact(text, exactFormats, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out DateTime exactTime)) {
                time = exactTime.TimeOfDay;
                return true;
            }

            if (DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out DateTime parsedTime)) {
                time = parsedTime.TimeOfDay;
                return true;
            }

            time = default;
            return false;
        }

        /// <summary>Reads the weekend of a WORKDAY.INTL or NETWORKDAYS.INTL call: a number, or seven digits that start on Monday.</summary>
        private bool TryResolveWeekendMask(string token, bool[] weekendMask, bool allowAllDays, out FormulaArgumentValue error) {
            error = default;
            if (string.IsNullOrWhiteSpace(token)) return true;
            if (!TryResolveFormulaValueArgument(token, out FormulaArgumentValue value) || value.IsUnevaluatedFormulaCache) return false;
            if (!value.Number.HasValue) {
                // Excel answers #VALUE! here even for another error, such as NETWORKDAYS.INTL(1,14,NA()).
                if (value.IsError || !TryParseWeekendTextMask(value.Text ?? string.Empty, weekendMask, allowAllDays))
                    error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }

            double code = Math.Truncate(value.Number.Value);
            if (code < 1 || code > 17 || !TryApplyWeekendCode((int)code, weekendMask)) error = FormulaArgumentValue.Error("#NUM!");
            return true;
        }

        private static bool[] DefaultWeekendMask() {
            var weekendMask = new bool[7];
            weekendMask[(int)DayOfWeek.Saturday] = true;
            weekendMask[(int)DayOfWeek.Sunday] = true;
            return weekendMask;
        }

        private static bool TryParseWeekendTextMask(string text, bool[] weekendMask, bool allowAllDays) {
            if (text.Length != 7 || text.Any(ch => ch != '0' && ch != '1') || (!allowAllDays && text.All(ch => ch == '1'))) {
                return false;
            }

            Array.Clear(weekendMask, 0, weekendMask.Length);
            for (int index = 0; index < text.Length; index++) {
                DayOfWeek day = index == 6 ? DayOfWeek.Sunday : (DayOfWeek)(index + 1);
                weekendMask[(int)day] = text[index] == '1';
            }

            return true;
        }

        private static bool TryApplyWeekendCode(int weekendCode, bool[] weekendMask) {
            Array.Clear(weekendMask, 0, weekendMask.Length);
            switch (weekendCode) {
                case 1:
                    weekendMask[(int)DayOfWeek.Saturday] = true;
                    weekendMask[(int)DayOfWeek.Sunday] = true;
                    return true;
                case 2:
                    weekendMask[(int)DayOfWeek.Sunday] = true;
                    weekendMask[(int)DayOfWeek.Monday] = true;
                    return true;
                case 3:
                    weekendMask[(int)DayOfWeek.Monday] = true;
                    weekendMask[(int)DayOfWeek.Tuesday] = true;
                    return true;
                case 4:
                    weekendMask[(int)DayOfWeek.Tuesday] = true;
                    weekendMask[(int)DayOfWeek.Wednesday] = true;
                    return true;
                case 5:
                    weekendMask[(int)DayOfWeek.Wednesday] = true;
                    weekendMask[(int)DayOfWeek.Thursday] = true;
                    return true;
                case 6:
                    weekendMask[(int)DayOfWeek.Thursday] = true;
                    weekendMask[(int)DayOfWeek.Friday] = true;
                    return true;
                case 7:
                    weekendMask[(int)DayOfWeek.Friday] = true;
                    weekendMask[(int)DayOfWeek.Saturday] = true;
                    return true;
                default:
                    if (weekendCode >= 11 && weekendCode <= 17) {
                        DayOfWeek singleWeekendDay = weekendCode == 11 ? DayOfWeek.Sunday : (DayOfWeek)(weekendCode - 11);
                        weekendMask[(int)singleWeekendDay] = true;
                        return true;
                    }

                    return false;
            }
        }

        private static bool IsMaskedWeekend(DayOfWeek day, bool[] weekendMask) {
            return weekendMask[(int)day];
        }

    }
}
