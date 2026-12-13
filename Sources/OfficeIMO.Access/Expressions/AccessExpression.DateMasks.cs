using System.Globalization;
using System.Text;

namespace OfficeIMO.Access {
    public sealed partial class AccessExpression {
        // Parse the Access mask directly. In particular, "m" changes meaning after
        // an hour and a numeric day affects only month names that follow it.
        private static string FormatDateMask(object? value, string pattern, CultureInfo culture) {
            // Validate the entire mask even for Null so an unsupported format cannot
            // pass silently on an empty row. Only a supplied date produces output.
            var date = value is DateTime timestamp ? RequireDate(timestamp) : default;
            var dates = culture.DateTimeFormat;
            string suffix = "";
            foreach (string marker in MeridiemMarkers) {
                if (!pattern.EndsWith(marker, StringComparison.Ordinal)) continue;
                suffix = date.Hour < 12 ? marker.Substring(0, marker.Length / 2) : marker.Substring(marker.Length / 2 + 1);
                pattern = pattern.Substring(0, pattern.Length - marker.Length);
                break;
            }

            var result = new StringBuilder();
            bool numericDay = false, hasHour = false;
            char previous = '\0';
            for (int i = 0; i < pattern.Length;) {
                char token = char.ToLowerInvariant(pattern[i++]);
                if (token is ' ' or '-' or '.' or ',' or ':' or '/') {
                    if (token == '/') result.Append(dates.DateSeparator);
                    else if (token == ':') result.Append(dates.TimeSeparator);
                    else result.Append(token);
                    continue;
                }
                if (token == '"' && i + 1 < pattern.Length && pattern[i] == 'T' && pattern[i + 1] == '"') {
                    result.Append('T');
                    i += 2;
                    continue;
                }
                int start = i - 1;
                while (i < pattern.Length && char.ToLowerInvariant(pattern[i]) == token) i++;
                int width = i - start;
                if (token == 'm' && previous == 'h' && width <= 2) token = 'n';
                if (token == 'd' && width <= 2) numericDay = true;
                if (token == 'h') hasHour = true;
                result.Append((token, width) switch {
                    ('d', 1 or 2) => Digits(date.Day, width),
                    ('d', 3) => dates.GetAbbreviatedDayName(date.DayOfWeek),
                    ('d', 4) => dates.GetDayName(date.DayOfWeek),
                    ('m', 1 or 2) => Digits(date.Month, width),
                    ('m', 3) => numericDay ? dates.AbbreviatedMonthGenitiveNames[date.Month - 1] : dates.GetAbbreviatedMonthName(date.Month),
                    ('m', 4) => numericDay ? dates.MonthGenitiveNames[date.Month - 1] : dates.GetMonthName(date.Month),
                    ('y', 1) => Digits(date.DayOfYear, 1),
                    ('y', 2) => Digits(date.Year % 100, 2),
                    ('y', 4) => date.Year.ToString("D4", CultureInfo.InvariantCulture),
                    ('q', 1) => Digits((date.Month - 1) / 3 + 1, 1),
                    ('w', 1) => Digits((int)date.DayOfWeek + 1, 1),
                    ('w', 2) => Digits(WeekNumber(date, 0, 1), 1),
                    ('h', 1 or 2) => Digits(suffix.Length == 0 ? date.Hour : (date.Hour + 11) % 12 + 1, width),
                    ('n', 1 or 2) => Digits(date.Minute, width),
                    ('s', 1 or 2) => Digits(date.Second, width),
                    _ => throw new NotSupportedException("Unsupported Access format string.")
                });
                previous = token;
            }
            if (previous == '\0' || (suffix.Length != 0 && !hasHour))
                throw new NotSupportedException("Unsupported Access format string.");
            if (value == null) return "";
            if (value is not DateTime) throw new NotSupportedException("This format requires a date.");
            return result.Append(suffix).ToString();

            static string Digits(int number, int width) =>
                number.ToString(width == 2 ? "D2" : "D", CultureInfo.InvariantCulture);
        }

        private static readonly string[] MeridiemMarkers = { "AM/PM", "am/pm", "A/P", "a/p" };
    }
}
