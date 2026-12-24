namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateNetworkDays(IReadOnlyList<string> tokens, out double result) {
            result = 0;
            if (tokens.Count < 2 || tokens.Count > 3
                || !TryReadWorkday(tokens[0], out double startSerial)
                || !TryReadWorkday(tokens[1], out double endSerial)
                || !TryGetDateFromSerial(startSerial, out DateTime startDate)
                || !TryGetDateFromSerial(endSerial, out DateTime endDate)) {
                return false;
            }

            var holidays = new HashSet<double>();
            if (tokens.Count == 3 && !TryResolveHolidayDates(tokens[2], holidays)) {
                return false;
            }
            if (_formulaReferenceError.IsError) return true;

            int direction = Math.Floor(startSerial) <= Math.Floor(endSerial) ? 1 : -1;
            double current = Math.Floor(Math.Min(startSerial, endSerial));
            double last = Math.Floor(Math.Max(startSerial, endSerial));
            int days = 0;
            while (current <= last) {
                DayOfWeek weekday = GetFormulaWeekday(current);
                if (weekday != DayOfWeek.Saturday && weekday != DayOfWeek.Sunday
                    && !holidays.Contains(current)) {
                    days++;
                }

                current++;
            }

            result = days * direction;
            return true;
        }

        /// <summary>Reads a start or end date. Text that is no date makes the whole result <c>#VALUE!</c>.</summary>
        private bool TryReadWorkday(string token, out double serial) {
            if (TryEvaluateFormulaOrNumeric(token, out serial)) return true;
            if (!TryReadFormulaDateArgument(token, out int date, out FormulaArgumentValue error)) return false;
            serial = date;
            return !error.IsError || FailFormula(error.ErrorCode!);
        }

        private bool TryResolveHolidayDates(string token, HashSet<double> holidays) {
            IReadOnlyList<FormulaArgumentValue> values;
            if (token.IndexOf(':') >= 0) {
                if (!TryResolveFormulaRange(token, out values)) {
                    return false;
                }
            } else if (TryResolveFormulaArguments(token, out List<FormulaArgumentValue> arguments)) {
                values = arguments;
            } else {
                return false;
            }
            if (values.Any(value => value.IsUnresolvedFormula)) return false;

            foreach (var value in values) {
                if (value.Number.HasValue && TryGetDateFromSerial(value.Number.Value, out DateTime date)) {
                    holidays.Add(Math.Floor(value.Number.Value));
                }
            }

            return true;
        }

        private bool TryEvaluateWorkday(string function, IReadOnlyList<string> tokens, out double result) {
            result = 0;
            int maxTokens = function == "WORKDAY.INTL" ? 4 : 3;
            if (tokens.Count < 2 || tokens.Count > maxTokens
                || !TryEvaluateFormulaOrNumeric(tokens[0], out double startSerial)
                || !TryEvaluateFormulaOrNumeric(tokens[1], out double requested)
                || !TryGetDateFromSerial(startSerial, out DateTime current)) {
                return false;
            }

            bool[] weekendMask = DefaultWeekendMask();
            int holidayIndex = 2;
            if (function == "WORKDAY.INTL") {
                holidayIndex = 3;
                if (tokens.Count >= 3) {
                    if (!TryResolveWeekendMask(tokens[2], weekendMask, allowAllDays: false, out FormulaArgumentValue weekendError)) return false;
                    if (weekendError.IsError) return FailFormula(weekendError.ErrorCode!);
                }
            }

            var holidays = new HashSet<double>();
            if (tokens.Count > holidayIndex && !string.IsNullOrWhiteSpace(tokens[holidayIndex]) && !TryResolveHolidayDates(tokens[holidayIndex], holidays)) {
                return false;
            }
            if (_formulaReferenceError.IsError) return true;

            double days = Math.Truncate(requested);
            double currentSerial = Math.Floor(startSerial);
            if (days == 0) {
                result = currentSerial;
                return true;
            }

            int direction = days > 0 ? 1 : -1;
            double remaining = Math.Abs(days);
            while (remaining > 0) {
                currentSerial += direction;
                if (currentSerial < 0d || currentSerial >= DateSerialLimit) return FailFormula("#NUM!");
                if (!IsMaskedWeekend(GetFormulaWeekday(currentSerial), weekendMask) && !holidays.Contains(currentSerial)) {
                    remaining--;
                }
            }

            result = currentSerial;
            return true;
        }

    }
}
