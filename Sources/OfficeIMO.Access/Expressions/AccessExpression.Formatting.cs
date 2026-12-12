using System.Globalization;

namespace OfficeIMO.Access {
    public sealed partial class AccessExpression {
        internal static string GeneralDate(DateTime date, CultureInfo culture) =>
            date.ToString(date.Date == new DateTime(1899, 12, 30) ? "T" :
                date.TimeOfDay == TimeSpan.Zero ? "d" : "G", culture);

        private static DateTimeFormatInfo AccessMonthNames(CultureInfo culture) {
            // Access uses standalone month names even next to a day number.
            var dates = (DateTimeFormatInfo)culture.DateTimeFormat.Clone();
            dates.MonthGenitiveNames = dates.MonthNames;
            dates.AbbreviatedMonthGenitiveNames = dates.AbbreviatedMonthNames;
            return dates;
        }

        private static string FormatBoolean(object? value, string mask, CultureInfo culture) {
            if (value == null) return "";
            bool state = value switch {
                bool flag => flag,
                int integer => integer != 0,
                float single => single != 0,
                double number => number != 0,
                decimal amount => amount != 0,
                _ => throw new NotSupportedException("This format requires a Boolean or numeric value.")
            };
            return (culture.TwoLetterISOLanguageName, mask) switch {
                ("pl", "yes/no") => state ? "Tak" : "Nie",
                ("pl", "true/false") => state ? "Prawda" : "Fałsz",
                ("pl", "on/off") => state ? "Wł" : "Wył",
                ("en" or "iv", "yes/no") => state ? "Yes" : "No",
                ("en" or "iv", "true/false") => state ? "True" : "False",
                ("en" or "iv", "on/off") => state ? "On" : "Off",
                _ => throw new NotSupportedException("Boolean formats support English, Polish and invariant cultures.")
            };
        }

        private static string FormatValue(object? value, object? format, CultureInfo culture) {
            if (format is not string pattern || pattern.Length > 32)
                throw new NotSupportedException("Supply a supported Access format string.");
            string mask = pattern.ToLowerInvariant();
            if (mask is "yes/no" or "true/false" or "on/off")
                return FormatBoolean(value, mask, culture);
            if (mask is "general date" or "short date" or "medium date" or "long date" or
                "long time" or "medium time" or "short time") {
                if (value == null) return "";
                if (value is not DateTime timestamp) throw new NotSupportedException("This format requires a date.");
                var date = RequireDate(timestamp);
                return mask switch {
                    "short date" => date.ToString("d", culture),
                    "medium date" => date.ToString("dd-MMM-yy", AccessMonthNames(culture)),
                    "long date" => date.ToString("D", AccessMonthNames(culture)),
                    "medium time" => date.ToString("hh:mm tt", CultureInfo.InvariantCulture),
                    "long time" => date.ToString("T", culture),
                    "short time" => date.ToString("HH:mm", culture),
                    _ => GeneralDate(date, culture)
                };
            }
            string? dateFormat = mask switch {
                "yyyy-mm-dd" => "yyyy-MM-dd",
                "dd.mm.yyyy" => "dd.MM.yyyy",
                "yyyy-mm-dd hh:nn:ss" or "yyyy-mm-dd hh:mm:ss" => "yyyy-MM-dd HH:mm:ss",
                "hh:nn:ss" or "hh:mm:ss" => "HH:mm:ss",
                "hh:nn" or "hh:mm" => "HH:mm",
                _ => null
            };
            if (dateFormat != null) {
                if (value == null) return "";
                if (value is DateTime date) return RequireDate(date).ToString(dateFormat, CultureInfo.InvariantCulture);
                throw new NotSupportedException("This format requires a date.");
            }
            if (mask is "fixed" or "standard" or "percent" or "scientific" or "currency") {
                if (value == null) return "";
                if (NumericOperand(value) is not IFormattable number || number is not (int or double or decimal))
                    throw new NotSupportedException("This format requires a number.");
                return mask switch {
                    "fixed" => number.ToString("0.00;-0.00;0.00", culture),
                    "standard" => number.ToString("#,##0.00;-#,##0.00;0.00", culture),
                    "percent" => number.ToString("0.00%;-0.00%;0.00%", culture),
                    "scientific" => number.ToString("0.00E+00", culture),
                    _ => FormatCurrency(number, culture)
                };
            }
            if (pattern is "0" or "0.0" or "0.00" or "0.000" or "0.0000" or "#,##0" or "#,##0.00" or "0%" or "0.00%" ||
                (pattern.Length is >= 2 and <= 10 && pattern.All(c => c == '0'))) {
                return value switch {
                    null => "",
                    int number => number.ToString(pattern, culture),
                    float single => single.ToString(pattern, culture),
                    double number => number.ToString(pattern, culture),
                    decimal amount => amount.ToString(pattern, culture),
                    _ => throw new NotSupportedException("This format requires a number.")
                };
            }
            throw new NotSupportedException("Unsupported Access format string.");
        }

        private static string FormatCurrency(IFormattable number, CultureInfo culture) {
            // Access rounds midpoint ties away from zero. Standard .NET currency
            // formatting of a Double can instead use ties-to-even.
            int digits = culture.NumberFormat.CurrencyDecimalDigits;
            if (number is double real) {
                if (Math.Abs(real) >= 1e15) return real.ToString("C", culture);
                number = (decimal)real;
            }
            if (number is decimal amount) {
                var rounded = decimal.Round(amount, Math.Min(28, digits), MidpointRounding.AwayFromZero);
                return (rounded == 0 ? 0m : rounded).ToString("C", culture);
            }
            return number.ToString("C", culture);
        }
    }
}
