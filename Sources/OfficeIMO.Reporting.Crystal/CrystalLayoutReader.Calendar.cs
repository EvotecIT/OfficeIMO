namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    internal enum CalendarPart { Date, Combination, Clock }

    // Date, clock and combination settings have separate condition directories.
    // Read each with its owner's text allowance, including a stored but unused clock.
    internal readonly struct CalendarReader(bool versionFourteen, Func<CrystalRecordReader, string> readString) {
        internal (string Pattern, bool GregorianDate, bool AppendTwelveHourClock) Read(
            CrystalRecordReader date, CrystalRecordReader time, CrystalRecordReader combined, CrystalSavedFieldType type,
            out CalendarPart part, string? explicitFormat = null, bool database = false, bool embedded = false, bool calendarWeek = false,
            bool refreshed = false, bool inspect = false) {
            part = CalendarPart.Date;
            var (pattern, shortStyle, gregorian) = ReadDateFieldFormat(date, type, explicitFormat, database, calendarWeek);
            ReadUnsetReferences(date, 15, readString);
            Require(!(inspect || embedded || shortStyle) || date.Remaining == 0, "Additional date options");
            bool shortPrintDate = shortStyle && explicitFormat == "d";
            bool appendClock = false;
            if (type == CrystalSavedFieldType.Date || shortPrintDate || type == CrystalSavedFieldType.DateTime && explicitFormat is null) {
                bool dateOnly = type == CrystalSavedFieldType.Date || shortPrintDate;
                part = CalendarPart.Combination;
                int order = ReadOrder(combined);
                bool clock = !dateOnly && shortStyle && !refreshed && time.Remaining > 0 && order == 0;
                Require(clock || order == (dateOnly ? 0 : 2), "Combined date and time");
                part = CalendarPart.Clock;
                if (clock) appendClock = ReadCombinedClock(time);
                else if (inspect && time.Remaining > 0) {
                    Require(!dateOnly, "Clock on a date field");
                    ReadCombinedClock(time);
                }
            }
            return (pattern, gregorian, appendClock);
        }

        internal int ReadOrder(CrystalRecordReader wrapper) {
            var combined = wrapper.ReadRecord(0x00f4, Schema);
            Require(combined.Remaining == 8, "Combined date and time");
            int order = combined.ReadNarrow();
            Require(combined.Matches([0, 0, 0, 3, 32, 32, 0]), "Combined date and time");
            ReadUnsetReferences(wrapper, 2, readString);
            Require(wrapper.Remaining == 0, "Additional date or time options");
            return order;
        }

        private bool ReadCombinedClock(CrystalRecordReader wrapper) {
            var format = wrapper.ReadRecord(0x00f6, Schema);
            // All three components carry the no-hour, no-minute and no-second selectors.
            int style = format.ReadNarrow();
            bool hidden = versionFourteen && style == 1;
            Require((hidden ? format.Consume([1, 2, 2, 2]) : style == 0 && format.Consume([1, 1, 0, 0]))
                && readString(format) == (hidden ? "" : "AM") && readString(format) == (hidden ? "" : "PM")
                && readString(format) == ":" && readString(format) == ":" && format.Remaining == 0,
                "Combined date and time clock style");
            ReadUnsetReferences(wrapper, 9, readString);
            Require(wrapper.Remaining == 0, "Additional combined clock options");
            return !hidden;
        }

        private (string Format, bool ShortStyle, bool GregorianDate) ReadDateFieldFormat(CrystalRecordReader date,
            CrystalSavedFieldType type, string? explicitFormat, bool embeddedDatabase, bool calendarWeek) {
            var format = date.ReadRecord(0x00f2, Schema);
            int width = format.Remaining;
            int order = format.ReadNarrow();
            int year = format.ReadNarrow();
            int month = format.ReadNarrow();
            if (embeddedDatabase && order == 1 && year == 1 && month == 3 && type == CrystalSavedFieldType.DateTime && explicitFormat is null) {
                // Day-month-year order, with day and weekday suppressed, leaves the month-to-year separator.
                Require(format.Consume([2, 2, 2, 2, 1]) && readString(format).Length == 0, "Month and year date style");
                readString(format); // The day-to-month separator is unused.
                string separator = readString(format);
                Require(readString(format).Length == 0 && readString(format).Length == 0 && format.Matches([0, 0]),
                    "Month and year date style");
                return ("MMMM'" + separator.Replace("\\", "\\\\").Replace("'", "\\'") + "'yyyy", false, true);
            }

            Require(width == 37, "Unqualified date style width");
            Require(year == 1, "Unqualified date style");
            bool specialShortDate = versionFourteen && order == 0 && explicitFormat == "d" && type == CrystalSavedFieldType.DateTime;
            bool weeklyShortDate = order == 0 && type == CrystalSavedFieldType.DateTime && explicitFormat is null
                && calendarWeek;
            if (specialShortDate || weeklyShortDate || (order == 1 && explicitFormat is null or "d")) {
                byte separator = versionFourteen && order == 1 && type == CrystalSavedFieldType.Date && explicitFormat == "d"
                    && format.PeekByte(14) == '/' ? (byte)'/' : (byte)'-';
                Require(month == 1 && format.Matches([1, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, separator, 0,
                    0, 0, 0, 2, separator, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0]), "Unqualified date style");
                return ("d", true, false);
            }

            bool calendarShortDate = versionFourteen && type == CrystalSavedFieldType.Date && month == 0 && explicitFormat is null;
            Require(order == 2 && (type == CrystalSavedFieldType.DateTime || calendarShortDate), "Unqualified date style");
            if (month == 0 && explicitFormat is null or "d") {
                Require(format.Matches([0, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 47, 0,
                    0, 0, 0, 2, 47, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0]), "Unqualified date style");
                // System short date overrides the stored MDY components. Explicit special fields retain their wrapper rules.
                return ("d", explicitFormat is null, false);
            }

            Require(explicitFormat != "d" && month == 1 && format.Matches([1, 2, 2, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 47, 0,
                0, 0, 0, 2, 47, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0]), "Unqualified date style");
            return ("MM'/'dd'/'yyyy", false, false);
        }
    }
}
