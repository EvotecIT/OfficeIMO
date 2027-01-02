namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    internal enum CalendarField { None, PrintDate, ModificationDate, DataDate, DataTime }

    internal static CalendarField GetCalendarField((string Name, int Pool, int Index) field) => field switch {
        ("Print Date", 3, 0) => CalendarField.PrintDate,
        ("Modification Date", 3, 2) => CalendarField.ModificationDate,
        ("Data Date", 3, 4) => CalendarField.DataDate,
        ("Data Time", 3, 5) => CalendarField.DataTime,
        _ => CalendarField.None
    };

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
            bool shortPrintDate = (shortStyle || inspect) && explicitFormat == "d";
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
            Require(readString(combined) == "  " && combined.Remaining == 0, "Combined date and time");
            ReadUnsetReferences(wrapper, 2, readString);
            Require(wrapper.Remaining == 0, "Additional date or time options");
            return order;
        }

        internal string ReadRetrievalTime(CrystalRecordReader wrapper, CrystalRecordReader combined, out CalendarPart part) {
            part = CalendarPart.Clock;
            var format = wrapper.ReadRecord(0x00f6, Schema);
            Require(format.Consume([1, 1]), "Data time clock style");
            int hour = format.ReadNarrow();
            Require(hour is 0 or 1 && format.Consume([0, 2]), "Data time display style");
            string am = readString(format);
            string pm = readString(format);
            string minutes = readString(format);
            string seconds = readString(format);
            // The compact 24-hour form keeps an unused seconds separator and has no AM/PM labels.
            bool compact = versionFourteen && hour == 0 && am.Length == 0 && pm.Length == 0 && seconds == ":";
            Require(minutes == ":" && format.Remaining == 0 && (compact || (am == " am" && pm == " pm" && seconds.Length == 0)),
                "Data time display style");
            ReadUnsetReferences(wrapper, 9, readString);
            Require(wrapper.Remaining == 0, "Additional data time options");
            part = CalendarPart.Combination;
            Require(ReadOrder(combined) == (compact ? 0 : 3), "Combined date and time");
            return hour == 0 ? @"hh\:mm" : @"h\:mm";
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
            // The eight selectors are single bytes. They precede five counted strings and a
            // reserved word. Inactive separators
            // are still length checked and charged to the current text allowance.
            int order = format.ReadByte();
            int year = format.ReadByte();
            int month = format.ReadByte();
            var selectors = (format.ReadByte(), format.ReadByte(), format.ReadByte(), format.ReadByte(), format.ReadByte());
            string prefix = readString(format);
            string first = readString(format);
            string second = readString(format);
            Require(year == 1 && prefix.Length == 0 && readString(format).Length == 0 && readString(format).Length == 0
                && format.ReadUInt16() == 0 && format.Remaining == 0, "Unqualified date style");

            bool timestamp = type == CrystalSavedFieldType.DateTime;
            if (embeddedDatabase && timestamp && order == 1 && month == 3 && explicitFormat is null) {
                // Both day and weekday are hidden. Only the month-to-year separator is printed.
                Require(selectors == (2, 2, 2, 2, 1), "Month and year date style");
                return ("MMMM'" + second.Replace("\\", "\\\\").Replace("'", "\\'") + "'yyyy", false, true);
            }
            Require(first == second, "Date separators");
            bool special = versionFourteen && order == 0 && explicitFormat == "d" && timestamp;
            bool weekly = calendarWeek && order == 0 && timestamp && explicitFormat is null;
            if (special || weekly || (order == 1 && explicitFormat is null or "d")) {
                bool slash = versionFourteen && order == 1 && type == CrystalSavedFieldType.Date && explicitFormat == "d";
                Require(month == 1 && selectors == (1, 2, 1, 2, 1) && (first == "-" || slash && first == "/"), "Unqualified date style");
                return ("d", true, false);
            }
            bool calendarShortDate = versionFourteen && type == CrystalSavedFieldType.Date && month == 0 && explicitFormat is null;
            Require(order == 2 && first == "/" && (timestamp || calendarShortDate), "Unqualified date style");
            if (month == 0 && explicitFormat is null or "d") {
                Require(selectors == (0, 2, 1, 2, 1), "Unqualified date style");
                // System short date overrides the stored MDY components.
                return ("d", explicitFormat is null, false);
            }
            Require(explicitFormat != "d" && month == 1 && selectors == (1, 2, 2, 2, 1), "Unqualified date style");
            return ("MM'/'dd'/'yyyy", false, false);
        }
    }
}
