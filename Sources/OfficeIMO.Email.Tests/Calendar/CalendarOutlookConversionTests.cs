using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Tests;

/// <summary>Follows events, series and meeting messages between iCalendar, EML, MSG and PST with the default loss policy.</summary>
public sealed class CalendarOutlookConversionTests {
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void LargeSharedHeaderIsPreservedOnceWithoutLosingMeetings(int rejected) {
        string events = string.Concat(Enumerable.Range(0, 20).Select(i =>
            $"BEGIN:VEVENT\nUID:item-{i}\nDTSTAMP:20261001T120000Z\nDTSTART:20261006T070000Z\nDTEND:20261006T080000Z\nSUMMARY:Meeting-{i}\nEND:VEVENT\n"));
        var calendar = IcsDocument.Parse("BEGIN:VCALENDAR\nVERSION:2.0\nPRODID:-//Office//EN\n" + events + "END:VCALENDAR\n");
        string metadata = new string('a', 16384);
        calendar.Calendars[0].AddProperty("X-SHARED", metadata);
        if (rejected != 0) calendar.GetComponents("VEVENT").First().Properties.Add(new ContentLineProperty("END", "VTODO"));

        var imported = EmailPortableContentImport.FromCalendar(calendar);
        Assert.Contains(imported.Report.Diagnostics, warning => warning.Code == "EMAIL_ICALENDAR_SHARED_HEADER");
        Assert.Equal(20 - rejected, imported.Value.Count);
        for (int i = 0; i < imported.Value.Count; i++) {
            using EmailDocument item = imported.Value[i];
            Assert.Equal($"Meeting-{i + rejected}", item.Subject);
            var header = EmailPortableContentExport.ToCalendar(item).Document.Calendars[0];
            Assert.Equal(i == 0 ? metadata : null, header.GetFirstProperty("X-SHARED")?.Value);
        }
    }

    [Fact]
    public void ReplacedProductIdDoesNotReduceTheSharedHeader() {
        string events = string.Concat(Enumerable.Range(0, 20).Select(i =>
            Event($"meeting-{i}", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n")));
        var calendar = IcsDocument.Parse($"BEGIN:VCALENDAR\nVERSION:2.0\nPRODID:{new string('p', 16384)}\nX-COLOR:red\n{events}END:VCALENDAR\n");
        var imported = EmailPortableContentImport.FromCalendar(calendar);
        Assert.DoesNotContain(imported.Report.Diagnostics, warning => warning.Code == "EMAIL_ICALENDAR_SHARED_HEADER");
        Assert.Equal(20, imported.Value.Count);
        foreach (var item in imported.Value) {
            using (item) Assert.Equal("red", item.ToCalendar().Calendars[0].GetFirstProperty("X-COLOR")?.Value);
        }
    }

    private const string Warsaw =
        "BEGIN:VTIMEZONE\nTZID:Europe/Warsaw\nBEGIN:DAYLIGHT\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0200\nDTSTART:19700329T020000\n" +
        "RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU\nEND:DAYLIGHT\nBEGIN:STANDARD\nTZOFFSETFROM:+0200\nTZOFFSETTO:+0100\n" +
        "DTSTART:19701025T030000\nRRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU\nEND:STANDARD\nEND:VTIMEZONE\n";
    private const string Exchange =
        "BEGIN:VTIMEZONE\nTZID:Central European Standard Time\nBEGIN:STANDARD\nDTSTART:16010101T030000\nTZOFFSETFROM:+0200\n" +
        "TZOFFSETTO:+0100\nRRULE:FREQ=YEARLY;INTERVAL=1;BYDAY=-1SU;BYMONTH=10\nEND:STANDARD\nBEGIN:DAYLIGHT\n" +
        "DTSTART:16010101T020000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0200\nRRULE:FREQ=YEARLY;INTERVAL=1;BYDAY=-1SU;BYMONTH=3\n" +
        "END:DAYLIGHT\nEND:VTIMEZONE\n";
    private const string Zimbra =
        "BEGIN:VTIMEZONE\nTZID:Europe/Warsaw\nBEGIN:STANDARD\nDTSTART:19710101T030000\nTZOFFSETTO:+0100\nTZOFFSETFROM:+0200\n" +
        "RRULE:FREQ=YEARLY;WKST=MO;INTERVAL=1;BYMONTH=10;BYDAY=-1SU\nEND:STANDARD\nBEGIN:DAYLIGHT\nDTSTART:19710101T020000\n" +
        "TZOFFSETTO:+0200\nTZOFFSETFROM:+0100\nRRULE:FREQ=YEARLY;WKST=MO;INTERVAL=1;BYMONTH=3;BYDAY=-1SU\nEND:DAYLIGHT\nEND:VTIMEZONE\n";
    // The United States changed its rule in 2007, so a series over that year needs two Outlook rules.
    private const string NewYork =
        "BEGIN:VTIMEZONE\nTZID:America/New_York\n" +
        "BEGIN:DAYLIGHT\nDTSTART:19870405T020000\nRRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU;UNTIL=20060402T070000Z\n" +
        "TZOFFSETFROM:-0500\nTZOFFSETTO:-0400\nEND:DAYLIGHT\n" +
        "BEGIN:DAYLIGHT\nDTSTART:20070311T020000\nRRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU\n" +
        "TZOFFSETFROM:-0500\nTZOFFSETTO:-0400\nEND:DAYLIGHT\n" +
        "BEGIN:STANDARD\nDTSTART:19671029T020000\nRRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU;UNTIL=20061029T060000Z\n" +
        "TZOFFSETFROM:-0400\nTZOFFSETTO:-0500\nEND:STANDARD\n" +
        "BEGIN:STANDARD\nDTSTART:20071104T020000\nRRULE:FREQ=YEARLY;BYMONTH=11;BYDAY=1SU\n" +
        "TZOFFSETFROM:-0400\nTZOFFSETTO:-0500\nEND:STANDARD\nEND:VTIMEZONE\n";
    private const string Tokyo =
        "BEGIN:VTIMEZONE\nTZID:Asia/Tokyo\nBEGIN:STANDARD\nDTSTART:19700101T000000\nTZOFFSETFROM:+0900\nTZOFFSETTO:+0900\nEND:STANDARD\nEND:VTIMEZONE\n";
    private const string Join = "https://teams.example.com/l/meetup-join/19%3ameeting_a%40thread.v2/0?context=%7b%22Tid%22%3a%221%22%7d";
    private const string Tuesday = "DTSTART;TZID=Europe/Warsaw:20261006T090000\nDTEND;TZID=Europe/Warsaw:20261006T100000\n";

    public static TheoryData<string, string, string> Series => new TheoryData<string, string, string> {
        { "Google", Warsaw, Tuesday + "RRULE:FREQ=WEEKLY;UNTIL=20270629T215959Z;BYDAY=TU\nEXDATE;TZID=Europe/Warsaw:20261027T090000\n" },
        { "Exchange", Exchange, "DTSTART;TZID=Central European Standard Time:20261006T090000\n" +
            "DTEND;TZID=Central European Standard Time:20261006T100000\nRRULE:FREQ=WEEKLY;UNTIL=20270629T070000Z;INTERVAL=1;BYDAY=TU;WKST=MO\n" },
        { "Zimbra", Zimbra, "DTSTART;TZID=\"Europe/Warsaw\":20261006T090000\nDTEND;TZID=\"Europe/Warsaw\":20261006T100000\n" +
            "RRULE:FREQ=WEEKLY;UNTIL=20270630T215959Z;INTERVAL=1;BYDAY=TU\n" },
        { "zone without VTIMEZONE", "", Tuesday + "RRULE:FREQ=WEEKLY;UNTIL=20270629T215959Z;BYDAY=TU\n" },
        { "zone named by its Outlook display name", "",
            Tuesday.Replace("Europe/Warsaw", "\"(UTC+01:00) Sarajevo, Skopje, Warsaw, Zagreb\"") + "RRULE:FREQ=WEEKLY;COUNT=30\n" },
        { "zone named by a globally unique identifier", "",
            Tuesday.Replace("Europe/Warsaw", "/freeassociation.sourceforge.net/Europe/Warsaw") + "RRULE:FREQ=WEEKLY;COUNT=30;\n" },
        { "UTC", "", "DTSTART:20261006T070000Z\nDTEND:20261006T080000Z\nRRULE:FREQ=WEEKLY;COUNT=30\n" },
        { "all-day", "", "DTSTART;VALUE=DATE:20261224\nDTEND;VALUE=DATE:20261226\nRRULE:FREQ=YEARLY;COUNT=3\n" },
        { "all-day until a date", "", "DTSTART;VALUE=DATE:20261224\nRRULE:FREQ=WEEKLY;UNTIL=20270121\n" },
        { "first Tuesday", Warsaw, Tuesday + "RRULE:FREQ=MONTHLY;BYDAY=1TU;COUNT=12\n" },
        { "last Friday", Warsaw, "DTSTART;TZID=Europe/Warsaw:20261030T090000\nDTEND;TZID=Europe/Warsaw:20261030T100000\n" +
            "RRULE:FREQ=MONTHLY;BYDAY=-1FR;COUNT=12\n" },
        { "yearly first Tuesday", Warsaw, Tuesday + "RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1TU;COUNT=4\n" },
        { "date in UNTIL", Warsaw, Tuesday + "RRULE:FREQ=WEEKLY;UNTIL=20261201\n" },
        { "rule change", NewYork, "DTSTART;TZID=America/New_York:20060307T090000\nDTEND;TZID=America/New_York:20060307T100000\n" +
            "RRULE:FREQ=WEEKLY;COUNT=100\n" },
        { "end in another zone", Warsaw + Tokyo, "DTSTART;TZID=Europe/Warsaw:20261006T090000\nDTEND;TZID=Asia/Tokyo:20261006T170000\n" +
            "RRULE:FREQ=WEEKLY;COUNT=3\n" },
        { "moved occurrence in another zone", Warsaw + Tokyo, Tuesday + "RRULE:FREQ=WEEKLY;COUNT=5\nEND:VEVENT\nBEGIN:VEVENT\n" +
            "UID:series@example.com\nDTSTAMP:20260901T080000Z\nSUMMARY:Planning\nRECURRENCE-ID;TZID=Europe/Warsaw:20261013T090000\n" +
            "DTSTART;TZID=Asia/Tokyo:20261014T170000\nDTEND;TZID=Asia/Tokyo:20261014T183000\n" },
        { "RECURRENCE-ID in UTC", Warsaw, Tuesday + "RRULE:FREQ=WEEKLY;COUNT=5\nEND:VEVENT\nBEGIN:VEVENT\n" +
            "UID:series@example.com\nDTSTAMP:20260901T080000Z\nSUMMARY:Planning\nRECURRENCE-ID:20261027T080000Z\n" +
            "DTSTART;TZID=Europe/Warsaw:20261028T110000\nDTEND;TZID=Europe/Warsaw:20261028T120000\n" }
    };

    [Theory]
    [MemberData(nameof(Series))]
    public void SeriesKeepsItsOccurrencesThroughMsg(string name, string timeZones, string lines) {
        IcsDocument source = Parse(timeZones, Event("series@example.com", lines));

        OfficeConversionResult<IReadOnlyList<EmailDocument>> imported = EmailPortableContentImport.FromCalendar(source);
        EmailDocument stored = ThroughMsg(Assert.Single(imported.Value));
        IcsDocument exported = EmailPortableContentExport.ToCalendar(stored).Document;
        EmailConversionReport eml = new EmailDocumentWriter().AnalyzeConversion(stored, EmailFileFormat.Eml);

        Assert.True(eml.CanWrite, name + ": " + string.Join("; ", eml.Diagnostics.Select(value => value.Message)));
        Assert.True(imported.Report.Diagnostics.Count == 0, name + ": " + string.Join("; ", imported.Report.Diagnostics.Select(value => value.Message)));
        Assert.Equal(Expand(source), Expand(exported));
        Assert.True(Expand(source).Length > 1);
    }

    [Fact]
    public void ChangedOccurrenceListedBeforeItsSeriesBelongsToTheSeries() {
        const string changed = "BEGIN:VEVENT\nUID:series@example.com\nDTSTAMP:20260901T080000Z\nSUMMARY:Moved\n" +
            "RECURRENCE-ID;TZID=Europe/Warsaw:20261013T090000\nDTSTART;TZID=Europe/Warsaw:20261014T090000\n" +
            "DTEND;TZID=Europe/Warsaw:20261014T100000\nEND:VEVENT\n";
        IcsDocument source = Parse(Warsaw, changed + Event("series@example.com", Tuesday + "RRULE:FREQ=WEEKLY;COUNT=4\n"));

        EmailDocument stored = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(source).Value));

        Assert.Equal("Planning", stored.Subject);
        Assert.Equal(Expand(source), Expand(EmailPortableContentExport.ToCalendar(stored).Document));
    }

    [Fact]
    public void SeriesInAnUnknownZoneIsReportedAndNotMadeFloating() {
        IcsDocument source = Parse("", Event("series@example.com", "DTSTART;TZID=Nowhere/Unknown:20261006T090000\n" +
            "DTEND;TZID=Nowhere/Unknown:20261006T100000\nRRULE:FREQ=WEEKLY;COUNT=5\n"));

        OfficeConversionResult<IReadOnlyList<EmailDocument>> imported = EmailPortableContentImport.FromCalendar(source);

        Assert.Contains(imported.Report.Diagnostics, value => value.Code == "EMAIL_ICALENDAR_TIMEZONE_UNRESOLVED");
        Assert.Contains("TZID", BlockedMessage(Assert.Single(imported.Value)), StringComparison.Ordinal);
    }

    [Fact]
    public void OccurrenceMovedPastItsNeighbourIsReportedAndTheRestOfTheSeriesIsWritten() {
        IcsDocument source = Parse(Warsaw, Event("series@example.com", Tuesday + "RRULE:FREQ=WEEKLY;COUNT=4\nEND:VEVENT\nBEGIN:VEVENT\n" +
            "UID:series@example.com\nDTSTAMP:20260901T080000Z\nRECURRENCE-ID;TZID=Europe/Warsaw:20261013T090000\n" +
            "DTSTART;TZID=Europe/Warsaw:20261022T090000\nDTEND;TZID=Europe/Warsaw:20261022T100000\n"));
        EmailDocument document = Assert.Single(EmailPortableContentImport.FromCalendar(source).Value);
        var output = new MemoryStream();

        EmailConversionReport strict = new EmailDocumentWriter().AnalyzeConversion(document, EmailFileFormat.OutlookMsg);
        EmailSaveReport report = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report })
            .Write(document, output, EmailFileFormat.OutlookMsg);
        EmailDocument stored = new EmailDocumentReader().ReadDocument(output.ToArray()).Document;

        Assert.False(strict.CanWrite);
        EmailDiagnostic loss = Assert.Single(report.NativeDiagnostics, value => value.Code == "EMAIL_OUTLOOK_RECURRENCE_EXCEPTION_NOT_REPRESENTED");
        Assert.Contains("2026-10-13", loss.Message, StringComparison.Ordinal);
        Assert.Equal(new[] { "2026-10-06T07:00Z", "2026-10-20T07:00Z", "2026-10-27T08:00Z" },
            Expand(EmailPortableContentExport.ToCalendar(stored).Document).Select(value => value.Split(' ')[0]));

        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".pst");
        try {
            using EmailStorePstWriter writer = EmailStorePstWriter.Create(path, new EmailStorePstWriterOptions { LossPolicy = OfficeLossPolicy.Report });
            writer.AddItem(writer.AddFolder("Calendar"), document);
            Assert.Equal(OfficeConversionLossKind.Omission, Assert.Single(writer.Complete().Diagnostics, value => value.Code == loss.Code).LossKind);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void StartOutsideTheRuleIsReportedAndTheRuleKeepsItsOccurrences() {
        IcsDocument source = Parse(Warsaw, Event("series@example.com", Tuesday + "RRULE:FREQ=WEEKLY;COUNT=5;BYDAY=WE\n"));
        OfficeConversionResult<IReadOnlyList<EmailDocument>> imported = EmailPortableContentImport.FromCalendar(source);
        EmailDocument document = Assert.Single(imported.Value);

        EmailDocument stored = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report
        }).ToBytes(document, EmailFileFormat.OutlookMsg)).Document;

        Assert.Contains(imported.Report.Diagnostics, value => value.Code == "EMAIL_ICALENDAR_RECURRENCE_START_NOT_IN_RULE");
        Assert.Contains("DTSTART", BlockedMessage(document), StringComparison.Ordinal);
        Assert.Equal(new DateTimeOffset(2026, 10, 7, 7, 0, 0, TimeSpan.Zero), stored.Appointment!.Start);
        Assert.Equal(Expand(source).Skip(1), Expand(EmailPortableContentExport.ToCalendar(stored).Document));
    }

    [Fact]
    public void AppointmentsWrittenByOutlookExportWithTheDefaultPolicy() {
        EmailDocument message = EmailDocument.Load(Path.Combine(OutlookCorpus, "appointment.msg"));
        var starts = new List<DateTimeOffset?>();
        var exported = new List<DateTimeOffset>();

        void Export(EmailDocument document) {
            starts.Add(document.Appointment!.Start);
            exported.Add(Assert.Single(EmailPortableContentExport.ToCalendar(document).Document.ExpandOccurrences(
                document.Appointment.Start!.Value.AddDays(-2), document.Appointment.Start.Value.AddDays(2)).Occurrences).StartInstant);
        }

        Export(message);
        using (EmailStore store = EmailStore.Open(Path.Combine(OutlookCorpus, "Workshop.pst"))) {
            foreach (EmailStoreItemReference item in store.EnumerateItems()) {
                EmailDocument document = store.ReadItem(item).Document;
                if (document.Appointment?.Start != null) Export(document);
            }
        }

        Assert.True(message.Appointment!.StartTimeZone!.StateDecoded);
        Assert.True(starts.Count > 1);
        Assert.Equal(starts, exported.Select(value => (DateTimeOffset?)value));
    }

    // Outlook stores an all-day item as midnight in its time zone. The last column is the time zone: its hours from UTC, or
    // Warsaw or London, where summer time starts on 29 March 2026.
    [Theory]
    [InlineData("2026-12-23T23:00Z", "2026-12-24T23:00Z", "2026-12-24", "2026-12-25", "Warsaw")]
    [InlineData("2026-12-25T12:00Z", "2026-12-26T12:00Z", "2026-12-26", "2026-12-27", "12")]
    [InlineData("2026-12-25T10:00Z", "2026-12-26T10:00Z", "2026-12-26", "2026-12-27", "14")]
    [InlineData("2026-12-26T08:00Z", "2026-12-27T08:00Z", "2026-12-26", "2026-12-27", "-8")]
    [InlineData("2026-03-27T23:00Z", "2026-03-29T22:00Z", "2026-03-28", "2026-03-30", "Warsaw")]
    [InlineData("2026-10-23T22:00Z", "2026-10-25T23:00Z", "2026-10-24", "2026-10-26", "Warsaw")]
    [InlineData("2026-03-28T00:00Z", "2026-03-29T23:00Z", "2026-03-28", "2026-03-30", "London")]
    [InlineData("2026-12-25T12:00Z", "2026-12-26T12:00Z", "2026-12-26", "2026-12-27", "")]
    [InlineData("2026-12-26T08:00Z", "2026-12-27T08:00Z", "2026-12-26", "2026-12-27", "")]
    public void AllDayAppointmentKeepsItsDateInItsTimeZone(string start, string end, string firstDay, string dayAfter, string zone) {
        DateTime first = DateTime.Parse(firstDay, CultureInfo.InvariantCulture), after = DateTime.Parse(dayAfter, CultureInfo.InvariantCulture);
        string lastDay = after.AddDays(-1).ToString("dddd, d MMMM yyyy", CultureInfo.InvariantCulture);
        foreach (string place in new[] { "definition", "old rule", "series" }) {
            var appointment = new OutlookAppointment {
                IsAllDay = true, Start = DateTimeOffset.Parse(start, CultureInfo.InvariantCulture), End = DateTimeOffset.Parse(end, CultureInfo.InvariantCulture)
            };
            OutlookTimeZoneRule? rule = zone.Length == 0 ? null : zone == "Warsaw" ? WarsawRule() : zone == "London" ? LondonRule()
                : new OutlookTimeZoneRule { EffectiveYear = 1601, Flags = 2, BiasMinutes = -60 * int.Parse(zone, CultureInfo.InvariantCulture) };
            if (rule != null && place == "old rule") appointment.LegacyTimeZone = new OutlookTimeZoneStructure { Rule = rule };
            else if (rule != null) {
                var definition = new OutlookTimeZoneDefinition { KeyName = "Zone " + zone };
                definition.Rules.Add(rule);
                if (place == "series") appointment.RecurrenceTimeZone = definition;
                else appointment.StartTimeZone = appointment.EndTimeZone = definition;
            }
            EmailDocument stored = ThroughMsg(Appointment(appointment));
            EmailDocument sent = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(stored, EmailFileFormat.Eml)).Document;
            IcsDocument exported = EmailPortableContentExport.ToCalendar(stored).Document;
            OutlookAppointment reimported = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(exported).Value)).Appointment!;

            foreach (IcsDocument calendar in new[] { exported, EmailPortableContentExport.ToCalendar(sent).Document }) {
                ContentLineComponent component = Assert.Single(calendar.GetComponents("VEVENT"));
                Assert.Equal(IcsTemporalValue.Date(first), component.GetTemporalValue("DTSTART"));
                Assert.Equal(IcsTemporalValue.Date(after), component.GetTemporalValue("DTEND"));
            }
            string html = Regex.Replace(Regex.Replace(System.Net.WebUtility.HtmlDecode(stored.ToHtml()), "<[^>]*>", " "), "\\s+", " ");
            Assert.Contains("Start: " + first.ToString("dddd, d MMMM yyyy", CultureInfo.InvariantCulture) + " End: " + lastDay + " All day", html, StringComparison.Ordinal);
            // An imported date has no zone, so the item names the one in which its stored times are midnight.
            Assert.True(reimported.IsAllDay);
            Assert.Equal(first, reimported.StartTimeZone!.ConvertUtc(reimported.Start!.Value).DateTime);
            Assert.Equal(after, reimported.EndTimeZone!.ConvertUtc(reimported.End!.Value).DateTime);
        }
    }

    // New Zealand is 12 hours ahead in July. Its midnight is a date, any other time there can belong to two days, and a zone
    // without rules says nothing about the day. An end without a zone is in the zone of the start.
    [Theory]
    [InlineData("rules", "2026-07-14T12:00Z", "2026-07-15")]
    [InlineData("rules", "2026-07-14T10:00Z", null)]
    [InlineData("rules", "2026-07-14T00:00Z", null)]
    [InlineData("name", "2026-07-14T00:00Z", null)]
    [InlineData("name", "2026-07-14T12:00Z", null)]
    [InlineData("old rule", "2026-07-14T12:00Z", "2026-07-15")]
    [InlineData("old rule", "2026-07-14T00:00Z", null)]
    public void AllDayAppointmentIsWrittenOnlyWhenItsZoneNamesTheDay(string zone, string start, string? date) {
        var rule = new OutlookTimeZoneRule { EffectiveYear = 1601, Flags = 2, BiasMinutes = -720 };
        DateTimeOffset first = DateTimeOffset.Parse(start, CultureInfo.InvariantCulture);
        var appointment = new OutlookAppointment { IsAllDay = true, Start = first, End = first.AddDays(1) };
        if (zone == "old rule") {
            appointment.LegacyTimeZone = new OutlookTimeZoneStructure { Rule = rule };
            appointment.TimeZoneStructure = OutlookTimeZoneBinary.EncodeStructure(appointment.LegacyTimeZone);
        } else {
            appointment.StartTimeZone = new OutlookTimeZoneDefinition { KeyName = "New Zealand Standard Time" };
            if (zone == "rules") appointment.StartTimeZone.Rules.Add(rule);
        }

        if (date == null) {
            Assert.Throws<OfficeConversionException>(() => EmailPortableContentExport.ToCalendar(Appointment(appointment)));
            return;
        }
        ContentLineComponent written = Assert.Single(EmailPortableContentExport.ToCalendar(Appointment(appointment)).Document.GetComponents("VEVENT"));
        Assert.Equal(IcsTemporalValue.Date(DateTime.Parse(date, CultureInfo.InvariantCulture)), written.GetTemporalValue("DTSTART"));
        Assert.Equal(IcsTemporalValue.Date(DateTime.Parse(date, CultureInfo.InvariantCulture).AddDays(1)), written.GetTemporalValue("DTEND"));
    }

    [Theory]
    [InlineData("name")]
    [InlineData("unreadable")]
    public void AllDayAppointmentIsNotWrittenWhenTheZoneOfItsEndIsNotReadable(string zone) {
        var definition = new OutlookTimeZoneDefinition { KeyName = "New Zealand Standard Time" };
        definition.Rules.Add(new OutlookTimeZoneRule { EffectiveYear = 1601, Flags = 2, BiasMinutes = -720 });
        var start = new DateTimeOffset(2026, 7, 14, 12, 0, 0, TimeSpan.Zero);
        var appointment = new OutlookAppointment { IsAllDay = true, Start = start, End = start.AddDays(1), StartTimeZone = definition };
        if (zone == "name") appointment.EndTimeZone = new OutlookTimeZoneDefinition { KeyName = "Somewhere" };
        else appointment.EndTimeZoneDefinition = new byte[] { 1, 2, 3 };

        Assert.Throws<OfficeConversionException>(() => EmailPortableContentExport.ToCalendar(Appointment(appointment)));
        // The page shows the stored times, because it cannot name the days.
        Assert.Contains("14 July 2026 12:00", System.Net.WebUtility.HtmlDecode(Appointment(appointment).ToHtml()), StringComparison.Ordinal);
    }

    [Fact]
    public void AllDayAppointmentOnTheLastDayOfTheCalendarHasNoEnd() {
        var start = new DateTimeOffset(9999, 12, 31, 0, 0, 0, TimeSpan.Zero);

        ContentLineComponent written = Assert.Single(EmailPortableContentExport.ToCalendar(Appointment(new OutlookAppointment {
            IsAllDay = true, Start = start, End = start.AddHours(23), DurationMinutes = 1440
        })).Document.GetComponents("VEVENT"));

        Assert.Equal(IcsTemporalValue.Date(start.DateTime), written.GetTemporalValue("DTSTART"));
        Assert.Null(written.GetFirstProperty("DTEND"));
        Assert.Null(written.GetFirstProperty("DURATION"));
    }

    [Fact]
    public void AllDayAppointmentStartsLaterWhenTheClocksSkipMidnight() {
        // Clocks go from 00:00 to 01:00 on the first Sunday of April in this zone, which is 5 hours behind UTC.
        var definition = new OutlookTimeZoneDefinition { KeyName = "Midnight" };
        definition.Rules.Add(new OutlookTimeZoneRule {
            EffectiveYear = 1601, Flags = 2, BiasMinutes = 300, DaylightBiasMinutes = -60,
            StandardTransition = new OutlookTimeZoneTransition(0, 10, 0, 1, 1, 0), DaylightTransition = new OutlookTimeZoneTransition(0, 4, 0, 1, 0, 0)
        });
        EmailDocument document = Appointment(new OutlookAppointment {
            IsAllDay = true, StartTimeZone = definition, EndTimeZone = definition,
            Start = new DateTimeOffset(2026, 4, 5, 5, 0, 0, TimeSpan.Zero), End = new DateTimeOffset(2026, 4, 6, 4, 0, 0, TimeSpan.Zero)
        });

        ContentLineComponent written = Assert.Single(EmailPortableContentExport.ToCalendar(document).Document.GetComponents("VEVENT"));

        Assert.Equal(IcsTemporalValue.Date(new DateTime(2026, 4, 5)), written.GetTemporalValue("DTSTART"));
        Assert.Equal(IcsTemporalValue.Date(new DateTime(2026, 4, 6)), written.GetTemporalValue("DTEND"));
    }

    [Fact]
    public void EventWithALargeAttachmentIsImportedAndKeepsItsSource() {
        string content = new string('A', 20 * 1024 * 1024);
        IcsDocument source = IcsDocument.Parse(string.Concat("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Example//EN\r\nBEGIN:VEVENT\r\nUID:large@example.com\r\n",
            "DTSTAMP:20260901T080000Z\r\nDTSTART:20261006T070000Z\r\nSUMMARY:Plans\r\nATTACH;ENCODING=BASE64;VALUE=BINARY:", content, "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"),
            new ContentLineLoadOptions { MaxInputBytes = 32 * 1024 * 1024, MaxUnfoldedLineBytes = 32 * 1024 * 1024 });

        EmailDocument document = Assert.Single(EmailPortableContentImport.FromCalendar(source).Value);
        IcsDocument exported = EmailPortableContentExport.ToCalendar(document, new EmailPortableContentOptions { MaxInputBytes = 64 * 1024 * 1024, MaxOutputBytes = 64 * 1024 * 1024 }).Document;

        Assert.Equal("Plans", document.Subject);
        Assert.Equal(content.Length, Assert.Single(exported.GetComponents("VEVENT")).GetFirstProperty("ATTACH")!.Value.Length);
    }

    [Fact]
    public void MeetingKeepsItsIdentityFromRequestToCancellation() {
        IcsDocument Message(string method, string status, int sequence) => Parse("", Event("040000008200E00074C5B7101A82E008-custom@example.com",
            "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\nSEQUENCE:" + sequence + "\n" + status +
            "ORGANIZER;CN=Ann:mailto:ann@example.com\nATTENDEE;CN=Bob;ROLE=REQ-PARTICIPANT:mailto:bob@example.com\n"), method);
        var identifiers = new List<string>();
        var uids = new List<string?>();
        foreach (IcsDocument source in new[] { Message("REQUEST", "", 0), Message("REQUEST", "", 1), Message("CANCEL", "STATUS:CANCELLED\n", 2) }) {
            EmailDocument stored = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(source).Value));
            identifiers.Add(BitConverter.ToString(stored.Appointment!.CleanGlobalObjectId!));
            IcsDocument exported = EmailPortableContentExport.ToCalendar(stored).Document;
            uids.Add(Value(exported, "UID"));
            Assert.Equal(source.Calendars[0].GetFirstProperty("METHOD")!.Value, exported.Calendars[0].GetFirstProperty("METHOD")!.Value);
        }

        Assert.Single(identifiers.Distinct());
        // MS-OXCICAL 2.1.3.1.1.20.26: a UID from another calendar is stored after this marker.
        Assert.Contains(BitConverter.ToString(Encoding.ASCII.GetBytes("vCal-Uid")), identifiers[0], StringComparison.Ordinal);
        Assert.Equal("040000008200E00074C5B7101A82E008-custom@example.com", Assert.Single(uids.Distinct()));
    }

    [Fact]
    public void ForeignUidHasTheIdentifierOfThePublishedExample() {
        // MS-ASEMAIL 4.3, example 2: the size counts the zero after the UID, and clients take one byte off to read it.
        IcsDocument source = Parse("", Event("{81412D3C-2A24-4E9D-B20E-11F7BBE92799}", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n"), "PUBLISH");

        EmailDocument document = Assert.Single(EmailPortableContentImport.FromCalendar(source).Value);

        Assert.Equal("BAAAAIIA4AB0xbcQGoLgCAAAAAAAAAAAAAAAAAAAAAAAAAAAMwAAAHZDYWwtVWlkAQAAAHs4MTQxMkQzQy0yQTI0LTRFOUQtQjIwRS0xMUY3QkJFOTI3OTl9AA==",
            Convert.ToBase64String(document.Appointment!.CleanGlobalObjectId!));
    }

    [Fact]
    public void MapiPropertiesDoNotChangeWhatAnItemSays() {
        EmailDocument document = Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero), End = new DateTimeOffset(2026, 12, 1, 10, 0, 0, TimeSpan.Zero)
        });
        document.From = new EmailAddress("ann@example.com");
        document.AddRecipient(EmailRecipientKind.To, new EmailAddress("bob@example.com"));
        string before = EmailPortableContentExport.ToCalendar(document).Document.ToIcs();

        document.Mapi.Set(new MapiPropertyKey<string>("Project", MapiPropertySets.PublicStrings, "Project", MapiPropertyType.Unicode), "Apollo");

        Assert.Contains("METHOD:REQUEST", before, StringComparison.Ordinal);
        Assert.Equal(before, EmailPortableContentExport.ToCalendar(document).Document.ToIcs());
        Assert.Equal(Value(IcsDocument.Parse(before), "UID"), Value(EmailPortableContentExport.ToCalendar(ThroughMsg(document)).Document, "UID"));
    }

    [Fact]
    public void AssignedTaskStaysARequest() {
        IcsDocument source = IcsDocument.Parse("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Example//Calendar//EN\r\nMETHOD:REQUEST\r\nBEGIN:VTODO\r\n" +
            "UID:task@example.com\r\nDTSTAMP:20260715T080000Z\r\nDUE;VALUE=DATE:20260801\r\nSUMMARY:Report\r\nORGANIZER:mailto:ann@example.com\r\n" +
            "ATTENDEE;ROLE=REQ-PARTICIPANT:mailto:bob@example.com\r\nEND:VTODO\r\nEND:VCALENDAR\r\n");

        EmailDocument stored = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(source).Value));

        Assert.Equal("REQUEST", EmailPortableContentExport.ToCalendar(stored).Document.Calendars[0].GetFirstProperty("METHOD")!.Value);
    }

    [Fact]
    public void TimesThatNeedUtcPutBothEndpointsInUtc() {
        // 00:30Z is 02:30 in Warsaw, and 01:45Z is 02:45 after the clock was set back, which a local time cannot say.
        EmailDocument document = Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(2026, 10, 25, 0, 30, 0, TimeSpan.Zero), End = new DateTimeOffset(2026, 10, 25, 1, 45, 0, TimeSpan.Zero),
            StartTimeZone = WarsawDefinition(), EndTimeZone = WarsawDefinition()
        });

        IcsDocument calendar = EmailPortableContentExport.ToCalendar(document).Document;

        Assert.Equal("20261025T003000Z", Value(calendar, "DTSTART"));
        Assert.Equal("20261025T014500Z", Value(calendar, "DTEND"));
        Assert.DoesNotContain(calendar.Validate(), issue => issue.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void EntryThatCannotBeReadAgainIsReportedAndNotImported() {
        IcsDocument source = Parse("", Event("broken@example.com", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n"), "PUBLISH");
        Assert.Single(source.GetComponents("VEVENT")).Properties.Add(new ContentLineProperty("END", "VTODO"));

        OfficeConversionResult<IReadOnlyList<EmailDocument>> imported = EmailPortableContentImport.FromCalendar(source);

        Assert.Empty(imported.Value);
        Assert.Equal(OfficeConversionLossKind.Omission, Assert.Single(imported.Report.Diagnostics, value => value.Code == "EMAIL_ICALENDAR_ITEM_NOT_IMPORTED").LossKind);
    }

    [Fact]
    public void OutlookIdentifierIsTheUidOfEveryOccurrence() {
        // 040000008200E00074C5B7101A82E008, the date of an occurrence, a creation time and 16 bytes of data.
        byte[] identifier = Enumerable.Range(0, 56).Select(value => (byte)0).ToArray();
        new byte[] { 4, 0, 0, 0, 0x82, 0, 0xE0, 0, 0x74, 0xC5, 0xB7, 0x10, 0x1A, 0x82, 0xE0, 8 }.CopyTo(identifier, 0);
        identifier[36] = 16;
        for (int index = 40; index < 56; index++) identifier[index] = (byte)index;
        byte[] occurrence = (byte[])identifier.Clone();
        new byte[] { 0x07, 0xEA, 10, 13 }.CopyTo(occurrence, 16);
        var appointment = new OutlookAppointment {
            Start = new DateTimeOffset(2026, 10, 14, 7, 0, 0, TimeSpan.Zero), End = new DateTimeOffset(2026, 10, 14, 8, 0, 0, TimeSpan.Zero),
            StartTimeZone = WarsawDefinition(), GlobalObjectId = occurrence, CleanGlobalObjectId = identifier
        };
        EmailDocument document = Appointment(appointment);
        document.MessageClass = "IPM.Schedule.Meeting.Canceled";
        document.From = new EmailAddress("ann@example.com");
        document.AddRecipient(EmailRecipientKind.To, new EmailAddress("bob@example.com"));

        IcsDocument calendar = EmailPortableContentExport.ToCalendar(document).Document;
        EmailDocument stored = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(calendar).Value));

        Assert.Equal(BitConverter.ToString(identifier).Replace("-", ""), Value(calendar, "UID"));
        Assert.Equal(new DateTime(2026, 10, 13), Assert.Single(calendar.GetComponents("VEVENT")).GetTemporalValue("RECURRENCE-ID")!.Value.Value.Date);
        Assert.Equal(occurrence, stored.Appointment!.GlobalObjectId);
        Assert.Equal(identifier, stored.Appointment.CleanGlobalObjectId);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AppointmentsMadeInCodeGetTheirOwnUidAndACreationTime(bool hasAttendee) {
        DateTimeOffset start = new DateTimeOffset(2035, 1, 1, 9, 0, 0, TimeSpan.Zero);
        EmailDocument Create() {
            EmailDocument document = Appointment(new OutlookAppointment { Start = start, End = start.AddHours(1) });
            document.From = new EmailAddress("ann@example.com");
            if (hasAttendee) document.AddRecipient(EmailRecipientKind.To, new EmailAddress("bob@example.com"));
            return document;
        }
        EmailDocument first = Create();

        IcsDocument calendar = EmailPortableContentExport.ToCalendar(first).Document;

        Assert.Equal(Value(calendar, "UID"), Value(EmailPortableContentExport.ToCalendar(first).Document, "UID"));
        Assert.Equal(Value(calendar, "UID"), Value(EmailPortableContentExport.ToCalendar(ThroughMsg(first)).Document, "UID"));
        Assert.NotEqual(Value(calendar, "UID"), Value(EmailPortableContentExport.ToCalendar(Create()).Document, "UID"));
        Assert.True(Assert.Single(calendar.GetComponents("VEVENT")).GetTemporalValue("DTSTAMP")!.Value.Value < start.UtcDateTime.AddDays(-1));
    }

    [Theory]
    [InlineData("ACCEPTED", "IPM.Schedule.Meeting.Resp.Pos")]
    [InlineData("TENTATIVE", "IPM.Schedule.Meeting.Resp.Tent")]
    [InlineData("DECLINED", "IPM.Schedule.Meeting.Resp.Neg")]
    public void ResponseNamesTheOrganizerAndTheAnswerOfOneAttendee(string participation, string messageClass) {
        EmailDocument document = Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero), End = new DateTimeOffset(2026, 12, 1, 10, 0, 0, TimeSpan.Zero)
        });
        document.MessageClass = messageClass;
        document.From = new EmailAddress("bob@example.com", "Bob");
        document.AddRecipient(EmailRecipientKind.To, new EmailAddress("ann@example.com", "Ann"));

        IcsDocument calendar = EmailPortableContentExport.ToCalendar(ThroughMsg(document)).Document;
        EmailDocument stored = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(calendar).Value));

        ContentLineComponent component = Assert.Single(calendar.GetComponents("VEVENT"));
        ContentLineProperty attendee = Assert.Single(component.GetProperties("ATTENDEE"));
        Assert.Equal("REPLY", calendar.Calendars[0].GetFirstProperty("METHOD")!.Value);
        Assert.Equal("mailto:ann@example.com", component.GetFirstProperty("ORGANIZER")!.Value);
        Assert.Equal("mailto:bob@example.com", attendee.Value);
        Assert.Equal(participation, Assert.Single(attendee.GetParameter("PARTSTAT")!.Values));
        Assert.Equal(messageClass, stored.MessageClass);
        Assert.Equal("bob@example.com", stored.From!.Address);
        Assert.Equal("ann@example.com", Assert.Single(stored.Recipients).Address.Address);
    }

    [Fact]
    public void ResponseThatIsNamedOnlyByItsKindKeepsWhoAnswered() {
        EmailDocument document = Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero), Organizer = new EmailAddress("owner@example.com", "Owner")
        });
        document.MessageClass = null;
        document.MeetingCommunication = new OutlookMeetingCommunication { Kind = OutlookMeetingCommunicationKind.ResponseDeclined };
        document.From = new EmailAddress("alice@example.com", "Alice");
        document.AddRecipient(EmailRecipientKind.To, new EmailAddress("owner@example.com", "Owner"));

        ContentLineComponent component = Assert.Single(EmailPortableContentExport.ToCalendar(document).Document.GetComponents("VEVENT"));

        Assert.Equal("alice@example.com", ThroughMsg(document).From!.Address);
        ContentLineProperty attendee = Assert.Single(component.GetProperties("ATTENDEE"));
        Assert.Equal("mailto:alice@example.com DECLINED", attendee.Value + " " + Assert.Single(attendee.GetParameter("PARTSTAT")!.Values));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void OrganizerWithoutAMailAddressIsReportedAlsoWhenNobodyElseTakesPart(bool isNamed) {
        var directoryName = new EmailAddress("/o=Example/cn=Recipients/cn=owner", "Owner", "EX");
        EmailDocument document = Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero), MeetingStatus = 1, Organizer = isNamed ? directoryName : null
        });
        document.From = isNamed ? null : directoryName;

        if (isNamed) Assert.Contains("ORGANIZER", Assert.Throws<OfficeConversionException>(() => EmailPortableContentExport.ToCalendar(document)).Message, StringComparison.OrdinalIgnoreCase);
        else Assert.Null(Value(EmailPortableContentExport.ToCalendar(document).Document, "ORGANIZER"));
    }

    [Fact]
    public void WholeDaysWrittenWithTimesStayWholeWhenTheClocksChange() {
        const string zone = "BEGIN:VTIMEZONE\nTZID:Europe/Warsaw\nBEGIN:STANDARD\nDTSTART:19701025T030000\nTZOFFSETFROM:+0200\nTZOFFSETTO:+0100\nRRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU\nEND:STANDARD\n" +
            "BEGIN:DAYLIGHT\nDTSTART:19700329T020000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0200\nRRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU\nEND:DAYLIGHT\nEND:VTIMEZONE\n";
        IcsDocument source = Parse(zone, Event("days@example.com", "DTSTART;TZID=Europe/Warsaw:20260328T000000\nDTEND;TZID=Europe/Warsaw:20260330T000000\n" +
            "X-MICROSOFT-CDO-ALLDAYEVENT:TRUE\nRRULE:FREQ=WEEKLY;COUNT=3\n"));

        IcsDocument written = EmailPortableContentExport.ToCalendar(ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(source).Value))).Document;

        Assert.Equal("20260328 20260330", Value(written, "DTSTART") + " " + Value(written, "DTEND"));
    }

    [Fact]
    public void CounterProposalKeepsBothTimes() {
        IcsDocument source = Parse("", Event("counter@example.com", "DTSTART:20261201T130000Z\nDTEND:20261201T140000Z\n" +
            "X-MS-OLK-ORIGINALSTART:20261201T090000Z\nX-MS-OLK-ORIGINALEND:20261201T100000Z\nORGANIZER:mailto:ann@example.com\n" +
            "ATTENDEE;PARTSTAT=TENTATIVE:mailto:bob@example.com\n"), "COUNTER");

        EmailDocument stored = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(source).Value));
        IcsDocument exported = EmailPortableContentExport.ToCalendar(stored).Document;

        Assert.True(stored.MeetingCommunication!.IsCounterProposal);
        Assert.Equal(new DateTimeOffset(2026, 12, 1, 13, 0, 0, TimeSpan.Zero), stored.MeetingCommunication.ProposedStart);
        Assert.Equal(new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero), stored.Appointment!.Start);
        Assert.Equal("COUNTER", exported.Calendars[0].GetFirstProperty("METHOD")!.Value);
        Assert.Equal("20261201T130000Z", Value(exported, "DTSTART"));
        Assert.Equal("20261201T090000Z", Value(exported, "X-MS-OLK-ORIGINALSTART"));
    }

    [Theory]
    [InlineData("-//Google Inc//Google Calendar 70.9054//EN", "CREATED:20261120T080000Z\nLAST-MODIFIED:20261120T090000Z\nCLASS:PUBLIC\n" +
        "SEQUENCE:0\nSTATUS:CONFIRMED\nTRANSP:OPAQUE\nORGANIZER;CN=Ann:mailto:ann@example.com\n" +
        "ATTENDEE;CUTYPE=INDIVIDUAL;ROLE=REQ-PARTICIPANT;PARTSTAT=ACCEPTED;RSVP=TRUE;CN=Ann;X-NUM-GUESTS=0:mailto:ann@example.com\n" +
        "ATTENDEE;CUTYPE=INDIVIDUAL;ROLE=REQ-PARTICIPANT;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;CN=bob@example.com;X-NUM-GUESTS=0:mailto:bob@example.com\n")]
    [InlineData("Microsoft Exchange Server 2010", "CLASS:PUBLIC\nPRIORITY:1\nTRANSP:OPAQUE\nSTATUS:CONFIRMED\nSEQUENCE:0\n" +
        "ORGANIZER;CN=Ann:mailto:ann@example.com\nATTENDEE;ROLE=REQ-PARTICIPANT;PARTSTAT=ACCEPTED;RSVP=TRUE;CN=Ann:mailto:ann@example.com\n" +
        "ATTENDEE;ROLE=REQ-PARTICIPANT;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;CN=Bob:mailto:bob@example.com\n" +
        "X-MICROSOFT-CDO-APPT-SEQUENCE:0\nX-MICROSOFT-CDO-OWNERAPPTID:1234\nX-MICROSOFT-CDO-BUSYSTATUS:TENTATIVE\n" +
        "X-MICROSOFT-CDO-INTENDEDSTATUS:BUSY\nX-MICROSOFT-CDO-ALLDAYEVENT:FALSE\nX-MICROSOFT-CDO-IMPORTANCE:2\n" +
        "X-MICROSOFT-CDO-INSTTYPE:0\nX-MICROSOFT-DISALLOW-COUNTER:FALSE\n")]
    [InlineData("Microsoft Exchange Server 2010", "DESCRIPTION;LANGUAGE=en-US:You are invited.\\nJoin: " + Join + "\\n\nCLASS:PUBLIC\nPRIORITY:5\nTRANSP:OPAQUE\nSTATUS:CONFIRMED\nSEQUENCE:0\n" +
        "LOCATION;LANGUAGE=en-US:Microsoft Teams Meeting\nORGANIZER;CN=Ann:mailto:ann@example.com\nATTENDEE;ROLE=REQ-PARTICIPANT;PARTSTAT=ACCEPTED;RSVP=TRUE;CN=Ann:mailto:ann@example.com\n" +
        "ATTENDEE;ROLE=REQ-PARTICIPANT;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;CN=Bob:mailto:bob@example.com\nX-MICROSOFT-SKYPETEAMSMEETINGURL:" + Join + "\n" +
        "X-MICROSOFT-SKYPETEAMSPROPERTIES:{\"cid\":\"19:meeting_a@thread.v2\"}\nX-MICROSOFT-ONLINEMEETINGCONFLINK:conf:sip:ann@example.com\\;gruu\\;opaque=app:conf:focus:id:teams:2:0!19:meeting_a\n" +
        "X-MICROSOFT-ONLINEMEETINGINFORMATION:{\"OnlineMeetingChannelId\":null\\,\"OnlineMeetingProvider\":3}\nX-MICROSOFT-SCHEDULINGSERVICEUPDATEURL:https://api.example.com/update\n" +
        "X-MICROSOFT-DONOTFORWARDMEETING:FALSE\nX-MICROSOFT-REQUESTEDATTENDANCEMODE:DEFAULT\nX-MICROSOFT-ISRESPONSEREQUESTED:TRUE\nX-MICROSOFT-LOCATIONS:[]\n" +
        "BEGIN:VALARM\nDESCRIPTION:REMINDER\nTRIGGER;RELATED=START:-PT15M\nACTION:DISPLAY\nEND:VALARM\n")]
    [InlineData("-//Apple Inc.//macOS 15.1//EN", "SEQUENCE:0\nTRANSP:OPAQUE\nX-APPLE-TRAVEL-ADVISORY-BEHAVIOR:AUTOMATIC\nX-APPLE-CREATOR-IDENTITY:com.apple.calendar\n" +
        "LOCATION:Main Street 1\nX-APPLE-STRUCTURED-LOCATION;VALUE=URI;X-APPLE-RADIUS=70;X-TITLE=Office:geo:52.2,21.0\nORGANIZER;CN=Ann;EMAIL=ann@example.com:mailto:ann@example.com\n" +
        "ATTENDEE;CN=Ann;CUTYPE=INDIVIDUAL;EMAIL=ann@example.com;PARTSTAT=ACCEPTED;ROLE=CHAIR:mailto:ann@example.com\n" +
        "ATTENDEE;CN=Bob;CUTYPE=INDIVIDUAL;EMAIL=bob@example.com;PARTSTAT=NEEDS-ACTION;ROLE=REQ-PARTICIPANT;RSVP=TRUE:mailto:bob@example.com\n" +
        "BEGIN:VALARM\nX-WR-ALARMUID:0A1B\nUID:0A1B\nTRIGGER:-PT30M\nDESCRIPTION:Event reminder\nACTION:DISPLAY\nEND:VALARM\n")]
    public void InvitationFromAServiceConvertsToMsgAndKeepsWhatItSays(string producer, string details) {
        string calendar = "BEGIN:VCALENDAR\nPRODID:" + producer + "\nVERSION:2.0\nCALSCALE:GREGORIAN\nMETHOD:REQUEST\n" + Warsaw +
            Event("invite@example.com", Tuesday + details) + "END:VCALENDAR\n";
        byte[] eml = Encoding.UTF8.GetBytes(("From: Calendar service <calendar@example.net>\nTo: Bob <bob@example.com>\n" +
            "Subject: Planning\nDate: Fri, 20 Nov 2026 09:00:05 +0000\nMessage-ID: <transport@example.net>\nMIME-Version: 1.0\n" +
            "Content-Type: multipart/alternative; boundary=x\n\n--x\nContent-Type: text/plain; charset=utf-8\n\nYou are invited.\nJoin: " + Join + "\n" +
            "--x\nContent-Type: text/calendar; charset=utf-8; method=REQUEST\n\n" + calendar + "--x--\n").Replace("\n", "\r\n"));

        EmailDocument stored = ThroughMsg(new EmailDocumentReader().ReadDocument(eml).Document);
        IcsDocument exported = EmailPortableContentExport.ToCalendar(stored).Document;

        ContentLineComponent component = Assert.Single(exported.GetComponents("VEVENT"));
        Assert.Equal("IPM.Schedule.Meeting.Request", stored.MessageClass);
        Assert.Equal("invite@example.com", component.GetFirstProperty("UID")!.Value);
        Assert.Equal("mailto:ann@example.com", component.GetFirstProperty("ORGANIZER")!.Value);
        ContentLineProperty ann = Assert.Single(component.GetProperties("ATTENDEE"), value => value.Value == "mailto:ann@example.com");
        Assert.Equal("ACCEPTED", Assert.Single(ann.GetParameter("PARTSTAT")!.Values));
        Assert.Equal(details.Contains("PRIORITY:1"), component.GetFirstProperty("PRIORITY")?.Value == "1");
        Assert.Equal(Expand(Parse(Warsaw, Event("invite@example.com", Tuesday))), Expand(exported));
    }

    [Theory]
    [InlineData("PUBLISH")]
    [InlineData(null)]
    public void MailRecipientsOfAPublishedEventDoNotBecomeAttendees(string? method) {
        byte[] eml = Encoding.ASCII.GetBytes(("From: Ann <ann@example.com>\nTo: List <list@example.com>\nContent-Type: text/calendar; charset=utf-8\n\n" +
            Text("", Event("published@example.com", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n"), method)).Replace("\n", "\r\n"));
        EmailDocument stored = ThroughMsg(new EmailDocumentReader().ReadDocument(eml).Document);

        IcsDocument exported = EmailPortableContentExport.ToCalendar(stored).Document;

        Assert.Equal("IPM.Appointment", stored.MessageClass);
        Assert.Equal("PUBLISH", exported.Calendars[0].GetFirstProperty("METHOD")!.Value);
        Assert.Empty(Assert.Single(exported.GetComponents("VEVENT")).GetProperties("ATTENDEE"));
    }

    [Fact]
    public void AppointmentWithAttendeesInACalendarStaysAnAppointmentThroughEml() {
        IcsDocument source = Parse("", Event("own@example.com", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n" +
            "ORGANIZER:mailto:ann@example.com\nATTENDEE;PARTSTAT=ACCEPTED:mailto:bob@example.com\n"), "PUBLISH");
        EmailDocument stored = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(source).Value));

        byte[] eml = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report }).ToBytes(stored, EmailFileFormat.Eml);
        EmailDocument read = new EmailDocumentReader().ReadDocument(eml).Document;

        Assert.Equal("IPM.Appointment", read.MessageClass);
        Assert.Equal("bob@example.com", Assert.Single(read.Recipients).Address.Address);
    }

    [Theory]
    [InlineData("relay@example.com", "SMTP", "owner@example.com", false)]
    [InlineData("relay@example.com", "SMTP", "owner@example.com", true)]
    [InlineData("relay@example.com", "EX", "/o=Example/cn=Recipients/cn=owner", false)]
    public void AuthorOfAMeetingMadeInCodeStaysNextToItsOrganizer(string author, string addressType, string organizer, bool hasSender) {
        EmailDocument document = Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero), Organizer = new EmailAddress(organizer, "Owner", addressType)
        });
        document.MessageClass = "IPM.Schedule.Meeting.Request";
        document.From = new EmailAddress(author, "Relay");
        if (hasSender) document.Sender = new EmailAddress("sec@example.com", "Sec");
        document.AddRecipient(EmailRecipientKind.To, new EmailAddress("bob@example.com", "Bob"));

        EmailDocument stored = ThroughMsg(document);

        Assert.Equal(author, stored.From!.Address);
        Assert.Equal(organizer, stored.Appointment!.Organizer!.Address);
        Assert.Equal(hasSender ? "sec@example.com" : null, stored.Sender?.Address);
    }

    [Fact]
    public void MeetingFromARelayIsWrittenToAPstWithTheDefaultPolicy() {
        EmailDocument document = Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(2026, 12, 1, 9, 0, 0, TimeSpan.Zero), Organizer = new EmailAddress("owner@example.com", "Owner")
        });
        document.From = new EmailAddress("relay@example.com", "Relay");
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".pst");
        try {
            using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
            writer.AddItem(writer.AddFolder("Calendar"), document);
            OfficeDiagnostic diagnostic = Assert.Single(writer.Complete().Diagnostics, value => value.Code == "EMAIL_CALENDAR_ORGANIZER_IS_NOT_SENDER");
            Assert.Equal(OfficeConversionLossKind.None, diagnostic.LossKind);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(-60, -120)]
    [InlineData(-120, -60)]
    public void SeriesKeepsItsInstantsWhenItsZoneMovesAtNewYear(int bias, int nextBias) {
        var definition = new OutlookTimeZoneDefinition { KeyName = "Moved" };
        definition.Rules.Add(new OutlookTimeZoneRule { EffectiveYear = 1601, Flags = 2, BiasMinutes = bias });
        definition.Rules.Add(new OutlookTimeZoneRule { EffectiveYear = 2027, BiasMinutes = nextBias });
        var first = new DateTime(2026, 12, 30, 0, 30, 0);
        var recurrence = new OutlookRecurrence { Frequency = OutlookRecurrenceFrequency.Daily, Start = first, Duration = TimeSpan.FromMinutes(15),
            RangeKind = OutlookRecurrenceRangeKind.OccurrenceCount, OccurrenceCount = 4 };
        DateTimeOffset start = definition.ResolveLocal(first);
        EmailDocument document = Appointment(new OutlookAppointment {
            Start = start, End = start.AddMinutes(15), Recurrence = recurrence, StartTimeZone = definition, RecurrenceTimeZone = definition
        });

        IcsDocument exported = EmailPortableContentExport.ToCalendar(document).Document;

        Assert.Equal(Enumerable.Range(0, 4).Select(day => definition.ResolveLocal(first.AddDays(day)).UtcDateTime),
            exported.ExpandOccurrences(start.AddDays(-1), start.AddDays(9)).Occurrences.Select(value => value.StartInstant.UtcDateTime));
    }

    [Theory]
    [InlineData(OutlookRecurrenceRangeKind.OccurrenceCount)]
    [InlineData(OutlookRecurrenceRangeKind.EndDate)]
    [InlineData(OutlookRecurrenceRangeKind.NoEnd)]
    public void NightShiftEndsAtTheSameClockTimeWhenTheClocksChange(OutlookRecurrenceRangeKind range) {
        // Outlook ends the shift of 25 October at 03:30, two and a half hours after it began, because 02:00 comes twice.
        OutlookTimeZoneDefinition zone = WarsawDefinition();
        var first = new DateTime(2026, 10, 24, 1, 30, 0);
        EmailDocument stored = ThroughMsg(Appointment(new OutlookAppointment {
            Start = zone.ResolveLocal(first), End = zone.ResolveLocal(first.AddHours(2)), StartTimeZone = zone, RecurrenceTimeZone = zone,
            Recurrence = new OutlookRecurrence { Frequency = OutlookRecurrenceFrequency.Daily, Start = first, Duration = TimeSpan.FromHours(2), RangeKind = range,
                OccurrenceCount = range == OutlookRecurrenceRangeKind.OccurrenceCount ? 3 : null, EndDate = range == OutlookRecurrenceRangeKind.EndDate ? new DateTime(2026, 10, 26) : null }
        }));

        if (range == OutlookRecurrenceRangeKind.NoEnd) {
            Assert.Contains("EMAIL_ICALENDAR_SERIES_END_FOLLOWS_CLOCK", Assert.Throws<OfficeConversionException>(() => EmailPortableContentExport.ToCalendar(stored)).Message);
            Assert.NotEmpty(EmailPortableContentExport.ToCalendar(stored, new EmailPortableContentOptions { LossPolicy = OfficeLossPolicy.Report }).Document.GetComponents("VEVENT"));
            return;
        }
        IcsDocument calendar = EmailPortableContentExport.ToCalendar(stored).Document;
        Assert.Equal(new[] { "2026-10-24T01:30Z", "2026-10-25T02:30Z", "2026-10-26T02:30Z" }, Expand(calendar).Select(value => value.Split(' ')[1]));
        // The end Outlook gives the occurrence anyway is no change of the series.
        Assert.Empty(ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(calendar).Value)).Appointment!.Recurrence!.Exceptions);
    }

    [Fact]
    public void SeriesInAZoneNobodyKnowsIsReported() {
        var start = new DateTime(2026, 10, 24, 1, 30, 0);
        EmailDocument item = Appointment(new OutlookAppointment {
            Start = new DateTimeOffset(start, TimeSpan.Zero), End = new DateTimeOffset(start.AddHours(2), TimeSpan.Zero),
            Recurrence = new OutlookRecurrence { Frequency = OutlookRecurrenceFrequency.Daily, Start = start, Duration = TimeSpan.FromHours(2), TimeZoneId = "Nowhere/Known",
                RangeKind = OutlookRecurrenceRangeKind.OccurrenceCount, OccurrenceCount = 3 }
        });

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(item, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics, value => value.Code == "EMAIL_OUTLOOK_RECURRENCE_TIMEZONE_UNKNOWN");
    }

    [Fact]
    public void NotesAboutTheClockDoNotStopAPst() {
        IcsDocument source = Parse(Warsaw, Event("night@example.com", "DTSTART;TZID=Europe/Warsaw:20261020T230000\nDTEND;TZID=Europe/Warsaw:20261021T070000\nRRULE:FREQ=DAILY;COUNT=9\n" +
            "BEGIN:VALARM\nACTION:DISPLAY\nTRIGGER:-P1D\nEND:VALARM\n"));
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".pst");
        try {
            using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
            writer.AddItem(writer.AddFolder("Calendar"), Assert.Single(EmailPortableContentImport.FromCalendar(source).Value));
            OfficeDiagnostic[] notes = writer.Complete().Diagnostics.Where(value => value.Code.EndsWith("_CLOCK") || value.Code.EndsWith("_CLOCK_CHANGE")).ToArray();
            Assert.Equal(2, notes.Length);
            Assert.All(notes, value => Assert.Equal(OfficeConversionLossKind.None, value.LossKind));
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("UID:\n")]
    [InlineData("UID: \n")]
    [InlineData("")]
    public void EventsWithoutAUidAreImportedOneByOne(string uid) {
        IcsDocument source = Parse("", string.Concat(new[] { "First", "Second" }.Select(summary =>
            "BEGIN:VEVENT\n" + uid + "DTSTAMP:20260901T080000Z\nSUMMARY:" + summary + "\nDTSTART:20261201T090000Z\nEND:VEVENT\n")));

        OfficeConversionResult<IReadOnlyList<EmailDocument>> result = EmailPortableContentImport.FromCalendar(source);

        Assert.Equal(new[] { "First", "Second" }, result.Value.Select(document => document.Subject));
        Assert.All(result.Value, document => Assert.True(new EmailDocumentWriter().AnalyzeConversion(document, EmailFileFormat.OutlookMsg).CanWrite));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CalendarThatContainsItselfOrIsTooDeepIsRefused(bool isCycle) {
        IcsDocument source = Parse("", Event("nested@example.com", "DTSTART:20261201T090000Z\n"));
        ContentLineComponent component = source.Calendars[0].Components[0], inner = component.AddComponent("X-NESTED");
        if (isCycle) inner.Components.Add(component);
        else for (int depth = 0; depth < 20000; depth++) inner = inner.AddComponent("X-NESTED");

        Assert.Throws<InvalidDataException>(() => EmailPortableContentImport.FromCalendar(source));
    }

    [Fact]
    public void ImportKeepsTheZoneOfANestedComponent() {
        IcsDocument source = Parse(Tokyo, Event("nested@example.com", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n" +
            "BEGIN:X-ROOM\nDTSTART;TZID=Asia/Tokyo:20261201T180000\nEND:X-ROOM\n"));

        EmailDocument document = Assert.Single(EmailPortableContentImport.FromCalendar(source).Value);

        Assert.Single(EmailPortableContentExport.ToCalendar(document).Document.GetComponents("VTIMEZONE"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TextOfTheMessageIsMentionedWhereverItsPartIs(bool calendarFirst) {
        string calendar = "Content-Type: text/calendar; charset=utf-8\n\n" + Text("", Event("text@example.com", "DTSTART:20261201T090000Z\n"), "PUBLISH");
        const string text = "Content-Type: text/plain\n\nBring a pen\n";
        byte[] eml = Encoding.ASCII.GetBytes(("From: Ann <ann@example.com>\nMIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=x\n\n--x\n" +
            (calendarFirst ? calendar + "--x\n" + text : text + "--x\n" + calendar) + "--x--\n").Replace("\n", "\r\n"));

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(new EmailDocumentReader().ReadDocument(eml).Document, EmailFileFormat.OutlookMsg);

        Assert.True(report.CanWrite);
        Assert.Contains(report.Diagnostics, value => value.Code == "EMAIL_CALENDAR_TEXT_FROM_MESSAGE");
    }

    [Fact]
    public void HtmlDescriptionOfACalendarBecomesTheBody() {
        IcsDocument source = Parse("", Event("html@example.com", "DTSTART:20261201T090000Z\nDESCRIPTION:Agenda\nX-ALT-DESC;FMTTYPE=text/html:<p>Agenda\\, <b>all</b> of it</p>\n"));

        EmailDocument stored = ThroughMsg(Assert.Single(EmailPortableContentImport.FromCalendar(source).Value));

        Assert.Equal("Agenda", stored.Body.Text);
        Assert.Equal("<p>Agenda, <b>all</b> of it</p>", stored.Body.Html);
    }

    [Fact]
    public void AlarmThatDoesNothingIsNotAReminder() {
        IcsDocument source = Parse("", Event("none@example.com", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n" +
            "BEGIN:VALARM\nACTION:NONE\nTRIGGER;VALUE=DATE-TIME:19760401T005545Z\nEND:VALARM\n"));

        EmailDocument document = Assert.Single(EmailPortableContentImport.FromCalendar(source).Value);

        Assert.NotEqual(true, ThroughMsg(document).Appointment!.ReminderIsSet);
    }

    [Fact]
    public void ReminderComesFromTheAlarmOutlookCanShowAndTheOthersAreReported() {
        IcsDocument source = Parse("", Event("alarms@example.com", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n" +
            "BEGIN:VALARM\nACTION:EMAIL\nSUMMARY:Planning\nDESCRIPTION:Planning\nATTENDEE:mailto:bob@example.com\nTRIGGER:-P1D\nEND:VALARM\n" +
            "BEGIN:VALARM\nACTION:DISPLAY\nDESCRIPTION:Planning\nTRIGGER:-PT10M\nEND:VALARM\n"));

        EmailDocument document = Assert.Single(EmailPortableContentImport.FromCalendar(source).Value);

        Assert.Equal(10, document.Appointment!.ReminderDeltaMinutes);
        Assert.Contains("VALARM", BlockedMessage(document), StringComparison.Ordinal);
    }

    [Fact]
    public void ImportCreatesOneItemPerSeriesAndReportsOtherComponents() {
        IcsDocument source = Parse(Warsaw, Event("series@example.com", Tuesday + "RRULE:FREQ=WEEKLY;COUNT=3\n") +
            "BEGIN:VTODO\nUID:task@example.com\nDTSTAMP:20260901T080000Z\nSUMMARY:Order\nDUE:20261201T100000Z\nEND:VTODO\n" +
            "BEGIN:VJOURNAL\nUID:note@example.com\nDTSTAMP:20260901T080000Z\nSUMMARY:Notes\nEND:VJOURNAL\n" +
            "BEGIN:VEVENT\nUID:series@example.com\nDTSTAMP:20260901T080000Z\nSUMMARY:Planning\n" +
            "RECURRENCE-ID;TZID=Europe/Warsaw:20261013T090000\nDTSTART;TZID=Europe/Warsaw:20261013T110000\n" +
            "DTEND;TZID=Europe/Warsaw:20261013T120000\nEND:VEVENT\n" +
            Event("single@example.com", "DTSTART:20261201T090000Z\nDTEND:20261201T100000Z\n"));

        OfficeConversionResult<IReadOnlyList<EmailDocument>> result = EmailPortableContentImport.FromCalendar(source);
        string path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".pst");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                EmailStoreFolderId folder = writer.AddFolder("Calendar");
                foreach (EmailDocument document in result.Value) writer.AddItem(folder, document);
                writer.Complete();
            }
            using EmailStore store = EmailStore.Open(path);
            EmailDocument[] stored = store.EnumerateItems().Select(item => store.ReadItem(item).Document).ToArray();

            Assert.Equal(new[] { OutlookItemKind.Appointment, OutlookItemKind.Task, OutlookItemKind.Appointment },
                result.Value.Select(document => document.OutlookItemKind));
            Assert.Equal("EMAIL_ICALENDAR_COMPONENT_NOT_IMPORTED", Assert.Single(result.Report.Diagnostics).Code);
            EmailDocument series = Assert.Single(stored, document => document.Appointment?.Recurrence != null);
            Assert.Equal(Expand(source).Where(value => value.EndsWith("series@example.com", StringComparison.Ordinal)),
                Expand(EmailPortableContentExport.ToCalendar(series).Document));
        } finally {
            File.Delete(path);
        }
        Assert.Throws<OfficeLimitExceededException>(() => EmailPortableContentImport.FromCalendar(source, maxItems: 2));
    }

    private static string OutlookCorpus => Path.Combine(EmailTestRepository.FindRoot(), "Sources", "OfficeIMO.Email.Tests", "Corpora", "native-outlook-windows");

    private static OutlookTimeZoneRule WarsawRule() => new OutlookTimeZoneRule {
        EffectiveYear = 1601, Flags = 2, BiasMinutes = -60, DaylightBiasMinutes = -60,
        StandardTransition = new OutlookTimeZoneTransition(0, 10, 0, 5, 3, 0),
        DaylightTransition = new OutlookTimeZoneTransition(0, 3, 0, 5, 2, 0)
    };

    private static OutlookTimeZoneRule LondonRule() => new OutlookTimeZoneRule {
        EffectiveYear = 1601, Flags = 2, DaylightBiasMinutes = -60,
        StandardTransition = new OutlookTimeZoneTransition(0, 10, 0, 5, 2, 0),
        DaylightTransition = new OutlookTimeZoneTransition(0, 3, 0, 5, 1, 0)
    };

    private static OutlookTimeZoneDefinition WarsawDefinition() {
        var definition = new OutlookTimeZoneDefinition { KeyName = "Central European Standard Time" };
        definition.Rules.Add(WarsawRule());
        return definition;
    }

    private static EmailDocument Appointment(OutlookAppointment appointment) => new EmailDocument {
        OutlookItemKind = OutlookItemKind.Appointment, MessageClass = "IPM.Appointment", Subject = "Planning", Appointment = appointment
    };

    private static EmailDocument ThroughMsg(EmailDocument document) =>
        new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(document, EmailFileFormat.OutlookMsg)).Document;

    private static string BlockedMessage(EmailDocument document) {
        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(document, EmailFileFormat.OutlookMsg);
        Assert.False(report.CanWrite);
        return Assert.Single(report.Diagnostics, value => value.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE").Message;
    }

    private static string Event(string uid, string lines) =>
        "BEGIN:VEVENT\nUID:" + uid + "\nDTSTAMP:20260901T080000Z\nSUMMARY:Planning\n" + lines + "END:VEVENT\n";

    private static string Text(string timeZones, string components, string? method) => "BEGIN:VCALENDAR\nPRODID:-//Example//Calendar//EN\nVERSION:2.0\n" +
        (method == null ? "" : "METHOD:" + method + "\n") + timeZones + components + "END:VCALENDAR\n";

    private static IcsDocument Parse(string timeZones, string components, string? method = null) =>
        IcsDocument.Parse(Text(timeZones, components, method).Replace("\n", "\r\n"));

    private static string? Value(IcsDocument calendar, string property) =>
        Assert.Single(calendar.GetComponents("VEVENT")).GetFirstProperty(property)?.Value;

    private static string[] Expand(IcsDocument calendar) => calendar.ExpandOccurrences(
            new DateTimeOffset(2006, 1, 1, 0, 0, 0, TimeSpan.Zero), new DateTimeOffset(2036, 1, 1, 0, 0, 0, TimeSpan.Zero)).Occurrences
        .Select(value => string.Concat(value.StartInstant.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm'Z'", CultureInfo.InvariantCulture), " ",
            value.EndInstant.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm'Z'", CultureInfo.InvariantCulture), " ", value.Uid)).ToArray();
}
