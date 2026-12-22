using System.Globalization;
using System.Text;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Formats a serial with one date section, in invariant English, or returns null when the section is not supported.</summary>
        private static string? FormatWorksheetDateText(double serial, string section, ExcelDateSystem dateSystem) {
            section = SpreadsheetNumberFormatDisplay.CapitalizeMeridiem(section);
            DateTime date;
            try {
                date = SpreadsheetNumberFormatDisplay.HasFractionalSecondToken(section)
                    ? ExcelDateSystemConverter.FromSerialForDisplay(serial, dateSystem)
                    : ExcelDateSystemConverter.FromSerial(serial, dateSystem);
            } catch (ArgumentException) {
                return null;
            }
            if (dateSystem == ExcelDateSystem.NineteenHundred && serial >= 0d && serial < 61d
                && SpreadsheetNumberFormatDisplay.RoundToDisplayedTime(date, section).Date > date.Date) {
                // The displayed time rounds to midnight, so the calendar parts are those of the next day.
                serial = Math.Floor(serial) + 1d;
                date = ExcelDateSystemConverter.FromSerial(serial, dateSystem);
            }
            if (dateSystem == ExcelDateSystem.NineteenHundred && serial >= 0d && serial < 61d)
                section = SubstituteEarlyCalendar(serial, date, section);
            return SpreadsheetNumberFormatDisplay.FormatDateTimeValue(date, section, serial, CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Writes the calendar parts of a serial before March 1, 1900 into the section as literals, because its day 0,
        /// its February 29 and the weekdays Excel counts from them have no <see cref="DateTime"/>.
        /// </summary>
        private static string SubstituteEarlyCalendar(double serial, DateTime date, string section) {
            double wholeDay = Math.Floor(serial);
            int year = wholeDay == 0d ? 1900 : date.Year;
            int month = wholeDay == 0d ? 1 : date.Month;
            int day = wholeDay == 0d ? 0 : wholeDay == 60d ? 29 : date.Day;
            var weekday = (DayOfWeek)((wholeDay + 6d) % 7d);
            DateTimeFormatInfo names = SpreadsheetNumberFormatDisplay.GetTemporalFormat(section, CultureInfo.InvariantCulture);
            // These are Gregorian dates, which another calendar's month names do not describe.
            if (names.Calendar is not GregorianCalendar) names = CultureInfo.InvariantCulture.DateTimeFormat;
            var tokens = SpreadsheetNumberFormatSyntax.Parse(section).Tokens;
            var builder = new StringBuilder(section.Length);
            for (int index = 0; index < tokens.Count; index++) {
                SpreadsheetNumberFormatToken token = tokens[index];
                int length = token.Text.Length;
                char unit = token.Kind == SpreadsheetNumberFormatTokenKind.DateTimeSymbol ? char.ToLowerInvariant(token.Text[0]) : '\0';
                string? literal = unit switch {
                    'y' => (length <= 2 ? year % 100 : year).ToString(length <= 2 ? "00" : "0000", CultureInfo.InvariantCulture),
                    'd' => length >= 4 ? names.GetDayName(weekday) : length == 3 ? names.GetAbbreviatedDayName(weekday)
                        : day.ToString(length == 2 ? "00" : "0", CultureInfo.InvariantCulture),
                    'm' when !SpreadsheetNumberFormatDisplay.IsTemporalMinute(tokens, index) || length > 2 =>
                        length == 5 ? names.GetMonthName(month).Substring(0, 1) : length >= 4 ? names.GetMonthName(month)
                        : length == 3 ? names.GetAbbreviatedMonthName(month)
                        : month.ToString(length == 2 ? "00" : "0", CultureInfo.InvariantCulture),
                    _ => null
                };
                if (literal == null || IsMeridiemMarker(tokens, index)) builder.Append(token.Text);
                else foreach (char character in literal) builder.Append('\\').Append(character);
            }
            return builder.ToString();
        }

        // The M of AM/PM is tokenized as a date symbol but belongs to the marker.
        private static bool IsMeridiemMarker(IReadOnlyList<SpreadsheetNumberFormatToken> tokens, int index) =>
            index > 0 && tokens[index].Text.Length == 1 && tokens[index - 1].Kind == SpreadsheetNumberFormatTokenKind.Other
            && tokens[index - 1].Text[0] is 'A' or 'a' or 'P' or 'p';
    }
}
