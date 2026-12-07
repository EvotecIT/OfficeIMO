using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateNetworkDaysIntl(string arguments, out FormulaArgumentValue result) {
            result = default;
            var tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count < 2 || tokens.Count > 4) return false;
            if (!TryReadFormulaDateArgument(tokens[0], out int start, out result)) return false;
            if (result.IsError) return true;
            if (!TryReadFormulaDateArgument(tokens[1], out int end, out result)) return false;
            if (result.IsError) return true;

            bool[] weekend = DefaultWeekendMask();
            if (tokens.Count > 2 && !string.IsNullOrWhiteSpace(tokens[2])) {
                if (!TryResolveFormulaValueArgument(tokens[2], out FormulaArgumentValue value)
                    || value.IsUnevaluatedFormulaCache) return false;

                if (!value.Number.HasValue) {
                    if (value.IsError || !TryParseWeekendTextMask(value.Text ?? string.Empty, weekend, allowAllDays: true)) {
                        result = FormulaArgumentValue.Error("#VALUE!");
                        return true;
                    }
                } else {
                    double code = Math.Truncate(value.Number.Value);
                    if (code < 1 || code > 17 || !TryApplyWeekendCode((int)code, weekend)) {
                        result = FormulaArgumentValue.Error("#NUM!");
                        return true;
                    }
                }
            }

            int low = Math.Min(start, end);
            int high = Math.Max(start, end);
            int length = high - low + 1;
            int firstWeekday = (int)GetFormulaWeekday(low);
            int count = (length / 7) * weekend.Count(isWeekend => !isWeekend);
            for (int day = 0; day < length % 7; day++)
                if (!weekend[(firstWeekday + day) % 7]) count++;

            if (tokens.Count == 4 && !string.IsNullOrWhiteSpace(tokens[3])) {
                if (!TryEvaluateArrayValue(tokens[3], 0, out FormulaArrayValue holidays, preserveScalarValue: true)) return false;
                var excluded = new HashSet<int>();
                double lastValidSerial = ToExcelDateSerial(DateTime.MaxValue.Date);
                foreach (FormulaArgumentValue holiday in holidays.Values) {
                    if (holiday.IsUnevaluatedFormulaCache || holiday.IsUnresolvedFormula) return false;
                    if (holiday.IsError) {
                        result = holiday;
                        return true;
                    }
                    if (!holiday.HasValue) continue;
                    if (!TryCoerceNetworkDay(holiday, out double serial)) {
                        result = FormulaArgumentValue.Error("#VALUE!");
                        return true;
                    }
                    double day = Math.Truncate(serial);
                    if (serial < 0 || day > lastValidSerial) {
                        result = FormulaArgumentValue.Error("#NUM!");
                        return true;
                    }
                    if (day >= low && day <= high && !weekend[(firstWeekday + (int)day - low) % 7])
                        excluded.Add((int)day);
                }
                count -= excluded.Count;
            }

            result = new FormulaArgumentValue(start <= end ? count : -count, null);
            return true;
        }

        private bool TryReadFormulaDateArgument(string token, out int date, out FormulaArgumentValue error) {
            date = 0;
            error = default;
            if (!TryResolveFormulaValueArgument(token, out FormulaArgumentValue value) || value.IsUnevaluatedFormulaCache) return false;
            if (value.IsError) {
                error = value;
                return true;
            }
            if (!TryCoerceNetworkDay(value, out double serial)) {
                error = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }

            double truncated = Math.Truncate(serial);
            if (serial < 0 || !TryGetDateFromSerial(truncated, out _)) {
                error = FormulaArgumentValue.Error("#NUM!");
                return true;
            }
            date = (int)truncated;
            return true;
        }

        private bool TryCoerceNetworkDay(FormulaArgumentValue value, out double serial) {
            serial = value.Number.GetValueOrDefault();
            if (value.IsBoolean) return false;
            if (value.Number.HasValue) return !double.IsNaN(serial) && !double.IsInfinity(serial);
            if (OfficeRoundTripText.TryParse(value.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out serial))
                return !double.IsNaN(serial) && !double.IsInfinity(serial);
            if (!TryParseFormulaDateText(value.Text ?? string.Empty, out DateTime date)) return false;
            serial = ToExcelDateSerial(date);
            return true;
        }
    }
}
