using System.Globalization;
using System.Text.RegularExpressions;

namespace OfficeIMO.Email.Tests;

/// <summary>
/// Puts random but valid calendars together, saves them as MSG and reads them back. The calendar then means the same, or the
/// report says what is lost.
/// </summary>
public sealed class CalendarRoundTripPropertyTests {
    // A wider run: set OFFICEIMO_CALENDAR_ROUND_TRIPS to the number of calendars.
    private static readonly int Count = int.TryParse(Environment.GetEnvironmentVariable("OFFICEIMO_CALENDAR_ROUND_TRIPS"), out int count) ? count : 600;

    [Fact]
    public void RandomCalendarMeansTheSameInMsgOrALossIsReported() {
        var failures = new List<string>();
        int kept = 0;
        for (int seed = 0; seed < Count; seed++) {
            Mail mail = new Generator(seed).Create();
            EmailDocument source = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(mail.Text)).Document;
            EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(source, EmailFileFormat.OutlookMsg);
            if (!report.CanWrite) {
                if (!report.Diagnostics.Any(value => value.LossKind != OfficeConversionLossKind.None && value.Message.Length > 0)) failures.Add("Seed " + seed + " is refused without a reason.");
                continue;
            }
            EmailDocument stored = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg)).Document;
            string[] notes = report.Diagnostics.Select(value => value.Code).ToArray();
            string? written = Export(stored, failures, "Seed " + seed + "\n" + mail.Text, out bool endsAreExact);
            if (written == null) continue;
            if (endsAreExact) {
                if (!notes.Contains(SeriesEnd)) failures.Add("Seed " + seed + " ends otherwise without a note.\n" + mail.Text);
                notes = notes.Where(value => value != SeriesEnd).ToArray();
            }
            var before = new PlainCalendar(mail.Calendar);
            string held = string.Join("\n", stored.Body.Text, stored.Body.Html, written);
            string[] missing = before.Links.Where(value => value.StartsWith("http")).Except(PlainCalendar.FindLinks(held).Concat(PlainCalendar.FindLinks(Unfold(written)))).ToArray();
            string visible = PlainCalendar.ReadMarkup(string.Join("\n", stored.Body.Text, stored.Body.Html, string.Join("\n", new PlainCalendar(written).Texts)));
            missing = missing.Concat(before.Texts.Where(value => visible.IndexOf(value, StringComparison.Ordinal) < 0)).ToArray();
            if (missing.Length > 0) {
                failures.Add(string.Concat("Seed ", seed, " silently loses ", string.Join(" and ", missing), "\n", mail.Text, "\n", held));
                continue;
            }
            string[] expected = before.Describe(before, notes), actual = new PlainCalendar(written).Describe(before, notes);
            if (expected.SequenceEqual(actual)) kept++;
            else failures.Add(string.Concat("Seed ", seed, " ", string.Join(",", notes), "\nexpected ", expected.Except(actual).FirstOrDefault(), "\nactual   ", actual.Except(expected).FirstOrDefault(),
                "\n", mail.Text, "\n", written));
        }
        Assert.True(failures.Count == 0, failures.Count + " of " + Count + "\n" + string.Join("\n\n", failures.Take(5)));
        // A comparison that finds a loss in everything would pass too.
        Assert.True(kept > Count / 4, kept + " of " + Count + " calendars were kept.");
    }

    [Fact]
    public void RandomItemMadeInCodeMeansTheSameBeforeAndAfterMsg() {
        var failures = new List<string>();
        for (int seed = 0; seed < Count / 3; seed++) {
            var generator = new Generator(seed);
            EmailDocument item = generator.CreateItem(out DateTime[]? starts, out TimeSpan length);
            string? before = Export(item, failures, "Seed " + seed, out _);
            EmailDocument stored = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(item, EmailFileFormat.OutlookMsg)).Document;
            string? after = Export(stored, failures, "Seed " + seed + "\n" + before, out bool endsAreExact);
            if (before == null || after == null) continue;
            PlainCalendar source = new PlainCalendar(before), kept = new PlainCalendar(after);
            string[] expected = source.Describe(source, new string[0]), actual = kept.Describe(source, new string[0]);
            if (!expected.SequenceEqual(actual)) {
                failures.Add(string.Concat("Seed ", seed, "\nexpected ", expected.Except(actual).FirstOrDefault(), "\nactual   ", actual.Except(expected).FirstOrDefault(), "\n", before, "\n", after));
            } else if (starts != null) {
                // Without exact ends only the starts can be the same.
                Func<string, string> read = endsAreExact ? value => value.Split(' ')[0] : value => value;
                string[] outlook = source.ListTimes(starts, length).Select(read).ToArray(), calendar = source.ListTimes().Select(read).ToArray();
                if (!outlook.SequenceEqual(calendar)) failures.Add(string.Concat("Seed ", seed, "\noutlook  ", outlook.Except(calendar).FirstOrDefault(),
                    "\ncalendar ", calendar.Except(outlook).FirstOrDefault(), "\n", before));
            }
        }
        Assert.True(failures.Count == 0, failures.Count + " of " + Count / 3 + "\n" + string.Join("\n\n", failures.Take(5)));
    }

    private const string SeriesEnd = "EMAIL_CALENDAR_SERIES_END_FOLLOWS_CLOCK";

    private static string Unfold(string text) => text.Replace("\r\n ", "").Replace("\\,", ",").Replace("\\;", ";").Replace("\\n", "\n");

    /// <summary>
    /// Writes the calendar of an item. A series without an end cannot list the occurrences that end at another time, which has to
    /// be reported.
    /// </summary>
    private static string? Export(EmailDocument item, List<string> failures, string description, out bool endsAreExact) {
        endsAreExact = false;
        try {
            return EmailPortableContentExport.ToCalendar(item).Document.ToIcs();
        } catch (OfficeConversionException exception) when (exception.Message.Contains("EMAIL_ICALENDAR_SERIES_END_FOLLOWS_CLOCK") &&
            (item.Appointment!.Recurrence!.RangeKind == OutlookRecurrenceRangeKind.NoEnd)) {
            endsAreExact = true;
            return EmailPortableContentExport.ToCalendar(item, new EmailPortableContentExportOptions { LossPolicy = OfficeLossPolicy.Report }).Document.ToIcs();
        } catch (OfficeConversionException exception) {
            failures.Add(description + "\n" + exception.Message);
            return null;
        }
    }

    private sealed class Mail {
        internal Mail(string text, string calendar) {
            Text = text;
            Calendar = calendar;
        }

        internal string Text { get; }
        internal string Calendar { get; }
    }

    private sealed class Generator {
        private static readonly string[] Days = { "SU", "MO", "TU", "WE", "TH", "FR", "SA" };
        private static readonly (string Id, string Text)[] Zones = {
            ("Europe/Warsaw", Changing("+0100", "+0200", "0329T020000", "3;BYDAY=-1SU", "1025T030000", "10;BYDAY=-1SU")),
            ("Eastern", Changing("-0500", "-0400", "0308T020000", "3;BYDAY=2SU", "1101T020000", "11;BYDAY=1SU")),
            ("South", Changing("+1000", "+1100", "1004T020000", "10;BYDAY=1SU", "0405T030000", "4;BYDAY=1SU")),
            ("India", "BEGIN:STANDARD\nDTSTART:19700101T000000\nTZOFFSETFROM:+0530\nTZOFFSETTO:+0530\nEND:STANDARD\n"),
            // It moves to another offset for good.
            ("Moved", "BEGIN:STANDARD\nDTSTART:20000101T000000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0100\nEND:STANDARD\nBEGIN:STANDARD\nDTSTART:20270101T000000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0300\nEND:STANDARD\n")
        };

        private readonly Random _random;
        private string _zone = "";
        private bool _isDate, _isUtc, _isTask;

        internal Generator(int seed) => _random = new Random(seed);

        private static string Changing(string standard, string daylight, string spring, string springRule, string autumn, string autumnRule) =>
            "BEGIN:DAYLIGHT\nDTSTART:2020" + First(spring, springRule) + "\nTZOFFSETFROM:" + standard + "\nTZOFFSETTO:" + daylight + "\nRRULE:FREQ=YEARLY;BYMONTH=" + springRule + "\nEND:DAYLIGHT\n" +
            "BEGIN:STANDARD\nDTSTART:2020" + First(autumn, autumnRule) + "\nTZOFFSETFROM:" + daylight + "\nTZOFFSETTO:" + standard + "\nRRULE:FREQ=YEARLY;BYMONTH=" + autumnRule + "\nEND:STANDARD\n";

        // The same rules in 2020, where the zones begin.
        private static string First(string change, string rule) => (rule switch {
            "3;BYDAY=-1SU" => "0329", "10;BYDAY=-1SU" => "1025", "3;BYDAY=2SU" => "0308", "11;BYDAY=1SU" => "1101", "10;BYDAY=1SU" => "1004", _ => "0405"
        }) + change.Substring(4);

        private bool Chance(int percent) => _random.Next(100) < percent;
        private string Pick(params string[] values) => values[_random.Next(values.Length)];

        internal Mail Create() {
            _isTask = Chance(20);
            _isDate = Chance(_isTask ? 40 : 20);
            _isUtc = !_isDate && Chance(35);
            (string id, string rules) = Zones[_random.Next(Zones.Length)];
            _zone = id;
            bool isMeeting = !_isTask && Chance(50);
            string method = _isTask ? "" : isMeeting ? Pick("REQUEST", "REQUEST", "REQUEST", "CANCEL", "PUBLISH") : Pick("", "PUBLISH");
            string kind = _isTask ? "VTODO" : "VEVENT";
            // Days on which the clocks change are more likely than others.
            DateTime day = Chance(30) ? DateTime.ParseExact(Pick("20260328", "20260329", "20261024", "20261025", "20260307", "20261031", "20261230", "20270101"), "yyyyMMdd", CultureInfo.InvariantCulture)
                : new DateTime(2026, 1, 1).AddDays(_random.Next(600));
            DateTime start = _isDate ? day : day.AddHours(Chance(80) ? _random.Next(7, 19) : _random.Next(24)).AddMinutes(15 * _random.Next(4));
            string people = isMeeting ? People() : "";
            string head = (Chance(95) ? "UID:item@example.com\n" : Pick("", "UID:\n")) + "DTSTAMP:20260101T080000Z\n";
            var item = new StringBuilder(head);
            string from = "Owner <owner@example.com>", to = isMeeting ? people.Contains("alice") ? "Alice <alice@example.com>" : "" : "Alice <alice@example.com>";
            if (Chance(6)) from = "Relay <relay@example.com>";

            TimeSpan length = _isDate ? TimeSpan.FromDays(_random.Next(1, 4)) : TimeSpan.FromMinutes(Chance(85) ? 30 * _random.Next(1, 6) : 60 * _random.Next(6, 40));
            bool isSeries = Chance(50);
            if (!_isDate && Chance(12)) {
                // A night, during which the clocks can change.
                start = day.AddHours(int.Parse(Pick("0", "1", "2", "22", "23"))).AddMinutes(30 * _random.Next(2));
                length = TimeSpan.FromMinutes(30 * _random.Next(1, 20));
            }
            string rule = isSeries ? Rule(ref start) : "";
            item.Append(_isTask && !isSeries ? TaskTimes(start, length) : EventTimes(start, length));
            string text = Texts("Planning");
            item.Append(text).Append(people);
            string? body = Chance(20) ? Linked(item) : null;
            if (_isTask) item.Append(TaskState());
            var changes = new StringBuilder();
            if (isSeries) {
                item.Append("RRULE:").Append(rule).Append('\n');
                DateTime[] starts = Starts(start, rule);
                if (Chance(30) && starts.Length > 2) item.Append(Times("EXDATE", starts[1 + _random.Next(starts.Length - 1)]));
                if (Chance(4)) item.Append(Times("RDATE", start.AddDays(_random.Next(1, 40))));
                if (Chance(45)) foreach (DateTime original in starts.Skip(1).OrderBy(_ => _random.Next()).Take(_random.Next(1, 3)).ToArray()) {
                    int revision = Chance(25) ? 5 : 0;
                    string[] versions = revision == 0 ? new[] { Change(kind, head, original, length, people) } : new[] {
                        Change(kind, head + "SEQUENCE:" + revision + "\n", original, length, people),
                        Outdated(Change(kind, head + "SEQUENCE:" + (revision - 1) + "\n", original, length, people)) };
                    if (Chance(50)) Array.Reverse(versions);
                    changes.Append(string.Concat(versions));
                }
            } else if (Chance(6)) {
                item.Append(Times(Pick("EXDATE", "RDATE"), Chance(50) ? start : start.AddDays(7)));
            } else if (Chance(6) && !_isTask) {
                item.Append(Times("RECURRENCE-ID" + (Chance(30) ? ";RANGE=THISANDFUTURE" : ""), start));
            }
            if (Chance(45)) item.Append(Alarm());
            if (Chance(4)) item.Append(Alarm());
            if (Chance(3)) item.Append("BEGIN:X-NESTED\nX-VALUE:1\nEND:X-NESTED\n");
            string calendar = "BEGIN:VCALENDAR\nPRODID:-//Example//Calendar//EN\nVERSION:2.0\n" + (method.Length == 0 ? "" : "METHOD:" + method + "\n") +
                (_isDate || _isUtc ? "" : "BEGIN:VTIMEZONE\nTZID:" + id + "\n" + rules + "END:VTIMEZONE\n") +
                "BEGIN:" + kind + "\n" + item + "END:" + kind + "\n" + changes + (Chance(2) ? "BEGIN:VJOURNAL\nUID:other@example.com\nEND:VJOURNAL\n" : "") + "END:VCALENDAR\n";
            string headers = "From: " + from + "\n" + (to.Length == 0 ? "" : "To: " + to + "\n") + (Chance(80) && text.Contains("SUMMARY:Planning") ? "Subject: Planning\n" : "");
            string part = "Content-Type: text/calendar; charset=utf-8\n\n" + calendar;
            if (body != null) part = "Content-Type: multipart/alternative; boundary=x\n\n--x\nContent-Type: " + body + "\n--x\n" + part + "--x--\n";
            return new Mail((headers + "MIME-Version: 1.0\n" + part).Replace("\n", "\r\n"), calendar);
        }

        /// <summary>An earlier version of a change, which means nothing any more, whatever it says.</summary>
        private string Outdated(string change) => Pick(change, change.Replace("RECURRENCE-ID", "RECURRENCE-ID;RANGE=THISANDFUTURE").Replace(";RANGE=THISANDFUTURE;RANGE=THISANDFUTURE", ";RANGE=THISANDFUTURE"),
            change.Substring(0, change.LastIndexOf("END:", StringComparison.Ordinal)) + "X-ROOM:9\nDESCRIPTION:Draft\n" + change.Substring(change.LastIndexOf("END:", StringComparison.Ordinal)),
            Regex.Replace(change, "(DTSTART|DTEND|DUE);TZID=[^:]*", "$1"));

        /// <summary>Adds a description with a link or markup and properties that repeat the link. Returns the text of a message around it.</summary>
        private string? Linked(StringBuilder item) {
            string link = "https://example.com/join?id=" + _random.Next(3) + Pick("", "&pwd=a", "/", "&pwd=a,b"), other = Pick(link, link, link, "https://example.com/other", link + "1", link.Substring(0, link.Length - 1));
            string properties = item.ToString();
            int at = properties.IndexOf("\nDESCRIPTION:", StringComparison.Ordinal);
            if (at >= 0) item.Remove(at + 1, properties.IndexOf('\n', at + 1) - at);
            string markup = "Agenda <a href=\"" + link.Replace("&", "&amp;") + "\">" + Pick("here", link.Replace("&", "&amp;")) + "</a><br>today";
            string text = Pick("Agenda " + link + " today", markup, markup, "Agenda <draft missing> today", "Agenda here today", "Costs < 5 today", "");
            if (text.Length > 0) item.Append("DESCRIPTION:" + Escape(text) + "\n");
            if (Chance(25)) item.Append("X-ALT-DESC;FMTTYPE=text/html:" + Escape(Pick(markup, "<p>" + text + "</p>")) + "\n");
            if (Chance(40)) item.Append(Pick("URL:", "URL;VALUE=URI:", "CONFERENCE;VALUE=URI:", "X-GOOGLE-CONFERENCE:", "X-MICROSOFT-SKYPETEAMSMEETINGURL:") + other + "\n");
            if (Chance(15)) item.Append("X-MICROSOFT-ONLINEMEETINGINFORMATION:{\"JoinUrl\":\"" + other + "\"}\n");
            if (Chance(50)) return null;
            string plain = PlainCalendar.ReadMarkup(text);
            return Pick("text/plain\n\n" + plain, "text/plain\n\n" + plain + " " + link, "text/plain\n\nHello. " + plain + "\n" + other + ".",
                "text/html\n\n<html><body>" + (text.IndexOf("<a", StringComparison.Ordinal) >= 0 ? text : plain) + "</body></html>") + "\n";
        }

        private static string Escape(string value) => value.Replace("\\", "\\\\").Replace(",", "\\,").Replace(";", "\\;");

        /// <summary>Makes an appointment or a task the way a program does. A series has the clock times Outlook gives it.</summary>
        internal EmailDocument CreateItem(out DateTime[]? starts, out TimeSpan length) {
            starts = null;
            bool isTask = Chance(20), isSeries = Chance(70);
            DateTime start = new DateTime(2026, int.Parse(Pick("3", "10", "6")), _random.Next(1, 29), _random.Next(24), 15 * _random.Next(4), 0);
            length = TimeSpan.FromMinutes(Chance(80) ? 30 * _random.Next(1, 20) : 60 * _random.Next(20, 60));
            var document = new EmailDocument { Subject = Chance(90) ? "Planning" : null };
            document.Body.Text = Chance(50) ? "Agenda https://example.com/a" : null;
            if (Chance(20)) document.MessageMetadata.Sensitivity = 2;
            if (Chance(20)) document.MessageMetadata.Importance = EmailMessageImportance.High;
            if (Chance(20)) document.MessageMetadata.Categories.Add("Red");
            if (Chance(15)) document.MessageId = "own@example.com";
            var instant = new DateTimeOffset(start, TimeSpan.Zero);
            if (isTask) {
                document.OutlookItemKind = OutlookItemKind.Task;
                document.MessageClass = "IPM.Task";
                document.Task = new OutlookTask { Due = new DateTimeOffset(start.Date.AddDays(1), TimeSpan.Zero), Status = _random.Next(3) };
                if (Chance(50)) document.Task.Start = new DateTimeOffset(start.Date, TimeSpan.Zero);
                if (Chance(30)) document.Task.PercentComplete = 0.5;
                return document;
            }
            document.OutlookItemKind = OutlookItemKind.Appointment;
            document.MessageClass = "IPM.Appointment";
            var appointment = document.Appointment = new OutlookAppointment { Start = instant, End = instant + length, Location = Chance(50) ? "Room 1" : null, BusyStatus = _random.Next(4) };
            if (Chance(30)) { appointment.ReminderIsSet = true; appointment.ReminderDeltaMinutes = 15; }
            if (Chance(20)) {
                document.From = new EmailAddress("owner@example.com", "Owner");
                document.AddRecipient(EmailRecipientKind.To, new EmailAddress("alice@example.com", "Alice"));
            }
            if (!isSeries) return document;
            string id = Pick("Europe/Warsaw", "Europe/Warsaw", "America/New_York", "Asia/Tokyo", "UTC");
            bool isWeekly = Chance(50), hasEnd = Chance(75);
            int count = _random.Next(1, 60), interval = _random.Next(1, 3);
            appointment.Recurrence = new OutlookRecurrence {
                Frequency = isWeekly ? OutlookRecurrenceFrequency.Weekly : OutlookRecurrenceFrequency.Daily, PatternKind = isWeekly ? OutlookRecurrencePatternKind.Week : OutlookRecurrencePatternKind.Day,
                DaysOfWeek = isWeekly ? (OutlookRecurrenceDays)(1 << (int)start.DayOfWeek) : OutlookRecurrenceDays.None, Interval = interval, Start = start, Duration = length, TimeZoneId = id,
                RangeKind = hasEnd ? OutlookRecurrenceRangeKind.OccurrenceCount : OutlookRecurrenceRangeKind.NoEnd, OccurrenceCount = hasEnd ? count : null
            };
            TimeZoneInfo zone = FindZone(id);
            appointment.Start = new DateTimeOffset(start, zone.IsInvalidTime(start) ? zone.BaseUtcOffset : zone.GetUtcOffset(start));
            appointment.End = appointment.Start + length;
            starts = PlainCalendar.FindDates(start, "FREQ=" + (isWeekly ? "WEEKLY" : "DAILY") + ";INTERVAL=" + interval + (hasEnd ? ";COUNT=" + count : "")).ToArray();
            return document;
        }

        private static TimeZoneInfo FindZone(string id) {
            string windows = id switch { "Europe/Warsaw" => "Central European Standard Time", "America/New_York" => "Eastern Standard Time", "Asia/Tokyo" => "Tokyo Standard Time", _ => "UTC" };
            try { return TimeZoneInfo.FindSystemTimeZoneById(windows); } catch (TimeZoneNotFoundException) { return TimeZoneInfo.FindSystemTimeZoneById(id); }
        }

        private string Write(string name, DateTime value) => name + (_isDate ? ";VALUE=DATE:" + value.ToString("yyyyMMdd") : (_isUtc ? ":" : ";TZID=" + _zone + ":") + value.ToString("yyyyMMdd'T'HHmmss") + (_isUtc ? "Z" : "")) + "\n";
        private string Times(string name, DateTime value) => Write(name, value);

        private string EventTimes(DateTime start, TimeSpan length) => Write("DTSTART", start) + (Chance(65) ? Write(_isTask ? "DUE" : "DTEND", start + length)
            : Chance(85) ? "DURATION:" + (_isDate ? "P" + length.Days + "D" : Chance(20) ? "P1D" : "PT" + (int)length.TotalMinutes + "M") + "\n" : "");

        private string TaskTimes(DateTime start, TimeSpan length) => Chance(20) ? "" : Chance(40) ? Write("DUE", start) : Chance(20) ? Write("DTSTART", start) : EventTimes(start, length);

        private string Texts(string summary) => (Chance(90) ? "SUMMARY:" + summary + "\n" : "") + (Chance(40) ? "LOCATION:" + Pick("Room 1", "Room 2\\, left") + "\n" : "") +
            (Chance(40) ? "DESCRIPTION:" + Pick("Agenda", "First\\nSecond") + "\n" : "") + (Chance(15) ? "CLASS:" + Pick("PRIVATE", "CONFIDENTIAL", "PUBLIC") + "\n" : "") +
            (Chance(15) ? "PRIORITY:" + Pick("1", "5", "9", "0", "3") + "\n" : "") + (Chance(15) ? "CATEGORIES:" + Pick("Red", "Red,Blue") + "\n" : "") +
            (_isTask ? "" : Busy()) + (Chance(15) ? "SEQUENCE:" + _random.Next(3) + "\n" : "") + (Chance(4) ? Pick("URL:https://example.com/", "COMMENT:Bring a pen", "GEO:50.0;19.0", "X-ROOM:7") + "\n" : "");

        private string Busy() => (Chance(20) ? "STATUS:" + Pick("CONFIRMED", "CONFIRMED", "TENTATIVE") + "\n" : "") + (Chance(20) ? "TRANSP:" + Pick("OPAQUE", "TRANSPARENT") + "\n" : "") +
            (Chance(15) ? "X-MICROSOFT-CDO-BUSYSTATUS:" + Pick("FREE", "BUSY", "TENTATIVE", "OOF") + "\n" : "");

        private string TaskState() => (Chance(30) ? "STATUS:" + Pick("NEEDS-ACTION", "IN-PROCESS", "COMPLETED") + "\n" : "") + (Chance(20) ? "PERCENT-COMPLETE:" + Pick("0", "50", "100") + "\n" : "") +
            (Chance(15) ? "COMPLETED:20260301T101500Z\n" : "");

        private string People() => (Chance(97) ? "ORGANIZER" + (Chance(80) ? ";CN=Owner" : "") + (Chance(8) ? ";SENT-BY=\"mailto:" + Pick("secretary", "relay") + "@example.com\"" : "") + ":mailto:owner@example.com\n" : "") +
            (Chance(95) ? Attendee("alice", "Alice") : "") + (Chance(40) ? Attendee("bob", "Bob") : "") + (Chance(25) ? Attendee("room", "Room") : "") +
            (Chance(10) ? "ATTENDEE;ROLE=CHAIR;PARTSTAT=ACCEPTED:mailto:owner@example.com\n" : "");

        private string Attendee(string mailbox, string name) => "ATTENDEE" + (mailbox == "room" ? ";CUTYPE=ROOM" : "") + (Chance(80) ? ";CN=" + name : "") +
            (Chance(50) ? ";ROLE=" + (mailbox == "room" ? "NON-PARTICIPANT" : Pick("REQ-PARTICIPANT", "REQ-PARTICIPANT", "OPT-PARTICIPANT")) : "") +
            (Chance(50) ? ";PARTSTAT=" + Pick("NEEDS-ACTION", "NEEDS-ACTION", "ACCEPTED", "DECLINED", "TENTATIVE") : "") + (Chance(50) ? ";RSVP=" + Pick("TRUE", "TRUE", "TRUE", "FALSE") : "") +
            (Chance(2) ? ";DELEGATED-TO=\"mailto:carol@example.com\"" : "") + ":mailto:" + mailbox + "@example.com\n";

        private string Alarm() => "BEGIN:VALARM\nACTION:" + Pick("DISPLAY", "DISPLAY", "DISPLAY", "AUDIO", "EMAIL") + "\nTRIGGER" + Pick(":-PT15M", ":-PT15M", ":PT0S", ":-P1D", ":-P1W", ":-PT24H", ":-P1DT2H",
            ";RELATED=END:-PT10M", ";VALUE=DATE-TIME:20260301T090000Z", ":PT5M") + "\nEND:VALARM\n";

        private string Rule(ref DateTime start) {
            string interval = Chance(25) ? ";INTERVAL=" + _random.Next(2, 4) : "", limit = Pick(";COUNT=" + _random.Next(1, 25), ";COUNT=" + _random.Next(1, 25), "", ";UNTIL");
            string day = Days[(int)start.DayOfWeek];
            int week = (start.Day - 1) / 7 + 1;
            string rule = _random.Next(8) switch {
                0 => "FREQ=DAILY" + interval,
                1 => "FREQ=WEEKLY" + interval,
                2 => "FREQ=WEEKLY" + interval + ";BYDAY=" + string.Join(",", Days.Where(value => value == day || Chance(30))) + (Chance(30) ? ";WKST=" + Pick("SU", "MO") : ""),
                3 => "FREQ=MONTHLY" + interval + (Chance(50) ? ";BYMONTHDAY=" + start.Day : ""),
                4 => "FREQ=MONTHLY" + interval + ";BYDAY=" + (week == 5 ? "-1" : week.ToString()) + day,
                5 => "FREQ=YEARLY" + (Chance(50) ? ";BYMONTH=" + start.Month : ""),
                6 => "FREQ=MONTHLY" + interval + ";BYDAY=MO,TU,WE,TH,FR;BYSETPOS=" + Pick("1", "-1"),
                // The first day is often not one of the rule.
                _ => "FREQ=WEEKLY" + interval + ";BYDAY=" + Pick("MO", "WE", "SA,SU")
            };
            if (limit == ";UNTIL") {
                DateTime last = start.AddDays(_random.Next(5, 400));
                limit += "=" + (_isDate ? last.ToString("yyyyMMdd") : last.ToString("yyyyMMdd'T'HHmmss'Z'"));
            }
            return rule + limit;
        }

        /// <summary>Finds some dates of the series with the reader of this test.</summary>
        private DateTime[] Starts(DateTime start, string rule) => PlainCalendar.FindDates(start, rule).Take(30).ToArray();

        private string Change(string kind, string head, DateTime original, TimeSpan length, string people) {
            var change = new StringBuilder("BEGIN:" + kind + "\n" + head + Times("RECURRENCE-ID" + (Chance(3) ? ";RANGE=THISANDFUTURE" : ""), original));
            if (Chance(10)) return change + "STATUS:CANCELLED\nEND:" + kind + "\n";
            DateTime moved = Chance(50) ? original : _isDate ? original.AddDays(_random.Next(-1, 2)) : original.AddMinutes(30 * _random.Next(-4, 5));
            if (Chance(80)) change.Append(Chance(80) ? EventTimes(moved, Chance(60) ? length : length + length) : Write("DTSTART", moved));
            if (Chance(60)) change.Append(Chance(50) ? "SUMMARY:Other\n" : Texts("Planning"));
            if (Chance(85)) change.Append(people);
            else if (people.Length > 0) change.Append(People());
            if (Chance(35)) change.Append(Alarm());
            return change + "END:" + kind + "\n";
        }
    }
}
