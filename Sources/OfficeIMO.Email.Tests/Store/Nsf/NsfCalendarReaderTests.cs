using System.Globalization;
using OfficeIMO.Email.Store;
using static OfficeIMO.Email.Tests.NsfSampleDatabases;
using static OfficeIMO.Email.Tests.NsfTestDatabase;

namespace OfficeIMO.Email.Tests;

/// <summary>
/// Reads calendar entries and tasks. No public database has any, so these follow the field descriptions that HCL publishes.
/// </summary>
public sealed class NsfCalendarReaderTests {
    private const string India = "Z=-3005$DO=0$ZX=48$ZN=India";

    [Fact]
    public void RebuildsARepeatingMeetingWithItsChangedAndDeletedOccurrences() {
        using EmailStore store = Open(CreateRepeatingMeeting());

        EmailStoreItem item = store.ReadItem(Assert.Single(store.EnumerateItems()));
        EmailDocument document = item.Document;
        Assert.Equal("Calendar", Assert.Single(store.Folders, folder => folder.ItemCount > 0).Name);
        Assert.Equal(OutlookItemKind.Appointment, document.OutlookItemKind);
        Assert.Equal("IPM.Appointment", document.MessageClass);
        Assert.Equal("Agenda", document.Body.Text);
        Assert.Equal("jane@example.com", document.From?.Address);
        Assert.Equal(new[] { "To john@example.com", "To ada@example.com", "Cc bob@example.com", "Room Blue@example.com" },
            document.Recipients.Select(recipient => recipient.Kind + " " + recipient.Address.Address));
        Assert.Equal(15, document.Appointment!.Reminder.DeltaMinutes);

        OutlookRecurrence recurrence = document.Appointment.Recurrence!;
        Assert.Equal((OutlookRecurrenceFrequency.Weekly, OutlookRecurrenceDays.Monday), (recurrence.Frequency, recurrence.DaysOfWeek));
        OutlookRecurrenceException moved = Assert.Single(recurrence.Exceptions);
        Assert.Equal((new DateTime(2026, 3, 23, 10, 0, 0), new DateTime(2026, 3, 24, 14, 0, 0), new DateTime(2026, 3, 24, 14, 30, 0), "Room 2"),
            (moved.OriginalStart, moved.Start, moved.End, moved.Location));

        Assert.Equal(new[] { "2026-03-02 15:00-16:00 Room 1", "2026-03-09 14:00-15:00 Room 1", "2026-03-24 18:00-18:30 Room 2", "2026-03-30 14:00-15:00 Room 1" },
            Expand(document).Select(Describe));
        AssertNoWarnings(store);

        // Outlook's format has the same occurrences.
        string destination = Path.Combine(Path.GetTempPath(), "officeimo-nsf-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            EmailStorePstExportReport report = store.SaveAsPst(destination, new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report });
            // Outlook keeps the text of a changed occurrence in a message of its own, which this library does not write.
            Assert.Contains(report.Diagnostics, item => item.Message.Contains("DESCRIPTION of a changed occurrence"));
            using EmailStore pst = EmailStore.Open(destination);
            EmailDocument copy = pst.ReadItem(Assert.Single(pst.EnumerateItems())).Document;
            Assert.Equal(Expand(document).Select(Describe), Expand(copy).Select(Describe));
        } finally {
            File.Delete(destination);
        }
    }

    public static TheoryData<string, string> Repeats => new() {
        { "2026-01-05 2026-01-06 2026-01-07", "FREQ=DAILY;COUNT=3" },
        { "2026-01-05 2026-01-08 2026-01-11 2026-01-14", "FREQ=DAILY;INTERVAL=3;COUNT=4" },
        { "2026-01-06 2026-01-08 2026-01-20 2026-01-22", "FREQ=WEEKLY;INTERVAL=2;WKST=MO;BYDAY=TU,TH;COUNT=4" },
        { "2026-01-04 2026-01-06 2026-01-18 2026-01-20", "FREQ=WEEKLY;INTERVAL=2;WKST=SU;BYDAY=SU,TU;COUNT=4" },
        { "2026-01-15 2026-02-15 2026-04-15", "FREQ=MONTHLY;BYMONTHDAY=15;COUNT=4" },
        { "2026-01-31 2026-02-28 2026-03-31", "FREQ=MONTHLY;BYMONTHDAY=-1;COUNT=3" },
        { "2026-01-13 2026-02-10 2026-03-10", "FREQ=MONTHLY;BYDAY=TU;BYSETPOS=2;COUNT=3" },
        { "2026-01-30 2026-02-27 2026-03-27 2026-04-24", "FREQ=MONTHLY;BYDAY=FR;BYSETPOS=-1;COUNT=4" },
        { "2026-12-24 2027-12-24 2028-12-24", "FREQ=YEARLY;BYMONTH=12;BYMONTHDAY=24;COUNT=3" },
        { "2026-11-26 2027-11-25 2028-11-23", "FREQ=YEARLY;BYMONTH=11;BYDAY=TH;BYSETPOS=4;COUNT=3" }
    };

    [Theory]
    [MemberData(nameof(Repeats))]
    public void FindsTheRuleThatHasExactlyTheStoredDates(string dates, string rule) {
        DateTime[] starts = dates.Split(' ').Select(date => DateTime.Parse(date, CultureInfo.InvariantCulture).AddHours(9)).ToArray();
        using EmailStore store = OpenSeries(starts);

        EmailDocument document = ReadSingle(store);

        Assert.Equal(rule, document.Appointment!.RecurrencePattern);
        Assert.Equal(starts, Expand(document).Select(occurrence => occurrence.StartInstant.UtcDateTime));
        AssertNoWarnings(store);
    }

    [Fact]
    public void KeepsDatesThatFollowNoRule() {
        DateTime[] near = { Utc(2026, 1, 5, 9), Utc(2026, 1, 6, 9), Utc(2026, 1, 19, 9), Utc(2026, 3, 4, 9) };
        using (EmailStore store = OpenSeries(near)) {
            EmailDocument document = ReadSingle(store);
            Assert.Equal(near, Expand(document).Select(occurrence => occurrence.StartInstant.UtcDateTime));
            Assert.Empty(document.Appointment!.Recurrence!.Exceptions);
            Assert.Single(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_REPEAT_IRREGULAR");
        }

        // A rule would have to leave out thousands of days.
        DateTime[] far = { Utc(2016, 1, 5, 9), Utc(2016, 1, 6, 9), Utc(2016, 1, 13, 9), Utc(2026, 3, 4, 9) };
        using (EmailStore store = OpenSeries(far)) {
            Assert.Equal(far, Expand(ReadSingle(store)).Select(occurrence => occurrence.StartInstant.UtcDateTime));
            Assert.Single(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_REPEAT_WITHOUT_RULE");
        }
    }

    [Theory]
    // Notes stores 4:00 to 20:00 in the time zone of the author. In India 4:00 is on the day before in UTC.
    [InlineData("2", India, "2026-05-03T22:30", "2026-05-05T14:30", "2026-05-04", "2026-05-06")]
    [InlineData("2", Eastern, "2026-07-04T08:00", "2026-07-05T00:00", "2026-07-04", "2026-07-05")]
    [InlineData("1", Eastern, "2026-01-10T09:00", "2026-01-11T01:00", "2026-01-10", "2026-01-11")]
    public void ReadsTheDaysOfAnEntryWithoutTimes(string type, string zone, string start, string end, string first, string after) {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Appointment"), Text("Subject", "Fair"), Text("AppointmentType", type), Text("ApptUNID", "7C"),
            Text("StartTimeZone", zone), Text("$BusyPriority", "2"), Text("OrgConfidential", "1"), Number("$Alarm", 1), Number("$AlarmOffset", -1), Text("$AlarmUnit", "D"),
            Time("CalendarDateTime", Parse(start)), Time("StartDateTime", Parse(start)), Time("EndDateTime", Parse(end)) });
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        OutlookAppointment appointment = document.Appointment!;
        Assert.True(appointment.IsAllDay);
        Assert.Equal((Parse(first), Parse(after)), (appointment.Start!.Value.UtcDateTime, appointment.End!.Value.UtcDateTime));
        Assert.Equal(0, appointment.BusyStatus);
        Assert.Equal(2, document.MessageMetadata.Sensitivity);
        // One day before 4:00 is 20 hours before the day begins.
        Assert.Equal(1200, appointment.Reminder.DeltaMinutes);
        AssertNoWarnings(store);
    }

    [Theory]
    // Holidays go from 0:00 to 23:59. The stored offset has no daylight saving time, so in summer they seem to start at 23:00.
    [InlineData("2026-01-10T05:00", "2026-01-11T04:59", "2026-01-10")]
    [InlineData("2026-07-04T04:00", "2026-07-05T03:59", "2026-07-04")]
    public void ReadsTheDayOfAHoliday(string start, string end, string day) {
        const byte easternWithDaylightTime = 0x85;
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Appointment"), Text("Subject", "Fair"), Text("AppointmentType", "1"), Text("ApptUNID", "7D"),
            Number("$Alarm", 1), Number("$AlarmOffset", -1), Text("$AlarmUnit", "D"), Time("CalendarDateTime", Parse(start), easternWithDaylightTime),
            Time("StartDateTime", Parse(start), easternWithDaylightTime), Time("EndDateTime", Parse(end), easternWithDaylightTime) });
        using EmailStore store = Open(builder);

        OutlookAppointment appointment = ReadSingle(store).Appointment!;

        Assert.True(appointment.IsAllDay);
        Assert.Equal((Parse(day), Parse(day).AddDays(1)), (appointment.Start!.Value.UtcDateTime, appointment.End!.Value.UtcDateTime));
        Assert.Equal(1440, appointment.Reminder.DeltaMinutes);
        AssertNoWarnings(store);
    }

    [Fact]
    public void KeepsTheTimesOfAnEntryWhoseTimeZoneIsNotKnown() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Appointment"), Text("AppointmentType", "2"), Text("StartTimeZone", "Z=5$DO=1$DL=13 9 9 1 1 1$ZN=Broken") }
            .Concat(Shown(new[] { Utc(2026, 5, 4, 12) }, 60)));
        using EmailStore store = Open(builder);

        OutlookAppointment appointment = ReadSingle(store).Appointment!;

        Assert.False(appointment.IsAllDay);
        Assert.Equal(Utc(2026, 5, 4, 12), appointment.Start!.Value.UtcDateTime);
        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_TIME_ZONE_UNREADABLE");
        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_ALL_DAY_UNCERTAIN");
    }

    [Fact]
    public void ListsWhatNotesShowsInTheCalendar() {
        DateTime[] start = { Utc(2026, 5, 4, 12) };
        var builder = new NsfTestDatabase();
        Item[] invitation = { Text("Form", "Notice"), Text("Topic", "Review"), Text("Chair", "ada@example.com"), Text("AppointmentType", "3") };
        builder.AddNote(invitation.Append(Text("NoticeType", "A")).Append(Text("BookFreeTime", "1")).Append(Number("_ViewIcon", 81)).Concat(Shown(start, 30)));
        builder.AddNote(new[] { Text("Form", "Appointment"), Text("Subject", "Declined"), Times("StartDateTime", start) });
        builder.AddNote(new[] { Text("Form", "Appointment"), Text("Subject", "Parent"), Text("Repeats", "1"), Text("ApptUNID", "1"), Times("RepeatDates", start) });
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        Assert.Equal("Review", document.Subject);
        // A meeting that was received and cancelled, accepted as tentative.
        Assert.Equal((7, 2, 1), (document.Appointment!.MeetingStatus, document.Appointment.ResponseStatus, document.Appointment.BusyStatus));
        Assert.StartsWith("2 ", Assert.Single(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CALENDAR_HIDDEN").Message);
    }

    [Theory]
    [InlineData(9, 2, true)]
    [InlineData(1, 1, false)]
    [InlineData(2, 0, false)]
    [InlineData(8, null, false)]
    public void ReadsATask(int state, int? status, bool isComplete) {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Task"), Text("Subject", "Write report"), Text("TaskType", "2"), Text("ApptUNID", "9F"), Text("Importance", "1"),
            Date("StartDateTime", Utc(2026, 5, 4)), Date("DueDateTime", Utc(2026, 5, 8)), Text("DueState", state.ToString(CultureInfo.InvariantCulture)),
            Text("AssignedTo", "john@example.com"), Text("Chair", "jane@example.com"), Text("Categories", "Finance"), Body("Numbers first") });
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        Assert.Equal("Tasks", Assert.Single(store.Folders, folder => folder.ItemCount > 0).Name);
        Assert.Equal((OutlookItemKind.Task, "IPM.Task", "Write report", "Numbers first"),
            (document.OutlookItemKind, document.MessageClass, document.Subject, document.Body.Text));
        Assert.Equal((Utc(2026, 5, 4), Utc(2026, 5, 8)), (document.Task!.Start!.Value.UtcDateTime, document.Task.Due!.Value.UtcDateTime));
        Assert.Null(document.Appointment);
        Assert.Equal((status, isComplete), (document.Task.Status, document.Task.IsComplete));
        Assert.Equal(state, document.Properties["Nsf:DueState"]);
        Assert.Equal(state == 8, store.Diagnostics.Any(item => item.Code == "EMAIL_STORE_NSF_TASK_REJECTED"));
        Assert.Equal(EmailMessageImportance.High, document.MessageMetadata.Importance);
        Assert.Equal("john@example.com", Assert.Single(document.Recipients).Address.Address);
        IcsDocument exported = document.ToCalendar();
        Assert.Contains("CATEGORIES:Finance", exported.ToIcs());
        Assert.Contains("DUE;VALUE=DATE:20260508", exported.ToIcs());
    }

    [Theory]
    [InlineData("I", "IPM.Schedule.Meeting.Request")]
    [InlineData("U", "IPM.Schedule.Meeting.Request")]
    [InlineData("C", "IPM.Schedule.Meeting.Canceled")]
    [InlineData("A", "IPM.Schedule.Meeting.Resp.Pos")]
    [InlineData("P", "IPM.Schedule.Meeting.Resp.Tent")]
    [InlineData("R", "IPM.Schedule.Meeting.Resp.Neg")]
    [InlineData("L", "IPM.Note")]
    public void ReadsTheCalendarContentOfMeetingMail(string type, string messageClass) {
        var builder = new NsfTestDatabase();
        builder.AddNote(Notice(type));
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        Assert.Equal("mail", Assert.Single(store.Folders, folder => folder.ItemCount > 0).Name);
        Assert.Equal(messageClass, document.MessageClass);
        Assert.Equal("Notice: Review", document.Subject);
        Assert.Equal("john@example.com", document.From?.Address);
        Assert.Equal(type == "L" ? null : Utc(2026, 5, 4, 12), document.Appointment?.Start?.UtcDateTime);
        Assert.Equal(type == "L", store.Diagnostics.Any(item => item.Code == "EMAIL_STORE_NSF_NOTICE_AS_MESSAGE"));
        AssertNoWarnings(store);
    }

    [Fact]
    public void ReadsBothTimesOfACounterproposal() {
        var builder = new NsfTestDatabase();
        builder.AddNote(Notice("T").Append(Time("NewStartDateTime", Utc(2026, 5, 5, 8))).Append(Time("NewEndDateTime", Utc(2026, 5, 5, 9))));
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        Assert.True(document.MeetingCommunication!.IsCounterProposal);
        Assert.Equal((Utc(2026, 5, 4, 12), Utc(2026, 5, 5, 8), Utc(2026, 5, 5, 9)), (document.Appointment!.Start!.Value.UtcDateTime,
            document.MeetingCommunication.ProposedStart!.Value.UtcDateTime, document.MeetingCommunication.ProposedEnd!.Value.UtcDateTime));
    }

    [Fact]
    public void ReportsAttendeesOfWhomOnlyTheNameIsKnown() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Appointment"), Text("Subject", "Review"), Text("AppointmentType", "3"), Text("ApptUNID", "3"),
            Text("Chair", "CN=Jane Doe/O=Example"), TextList("RequiredAttendees", "CN=John Roe/O=Example", "ada@example.com") }
            .Concat(Shown(new[] { Utc(2026, 5, 4, 12) }, 30)));
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);
        EmailPortableContentExportResult<IcsDocument> exported = EmailPortableContentExport.ToCalendar(document,
            new EmailPortableContentOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Equal("Jane Doe/Example", document.From?.DisplayName);
        Assert.Equal("John Roe/Example; ada@example.com", document.Appointment!.RequiredAttendees);
        Assert.Equal(1, document.Appointment.MeetingStatus);
        Assert.Contains("mailto:ada@example.com", exported.Document.ToIcs());
        Assert.False(exported.RetainedSemanticSource);
        Assert.Contains(exported.Diagnostics, item => item.Code == "EMAIL_ICALENDAR_ATTENDEE_ADDRESS_REQUIRED");
        Assert.Contains(exported.Diagnostics, item => item.Code == "EMAIL_ICALENDAR_ORGANIZER_ADDRESS_REQUIRED");
    }

    [Fact]
    public void AppliesTheLimitsToAllNotesOfARepeatingEntry() {
        var builder = new NsfTestDatabase();
        for (int week = 0; week < 20; week++) {
            DateTime[] start = { Utc(2026, 1, 5, 9).AddDays(7 * week) };
            builder.AddNote(new[] { Text("Form", "Appointment"), Text("ApptUNID", "1"), Text("Repeats", "1"), Times("RepeatInstanceDates", start), Body(new string('a', 4000)) }
                .Concat(Shown(start, 30)));
        }
        using EmailStore store = Open(builder, new EmailStoreReaderOptions { MaxDecodedPropertyBytes = 40_000 });

        Assert.Throws<OfficeLimitExceededException>(() => store.ReadItem(Assert.Single(store.EnumerateItems())));
    }

    [Fact]
    public void ReportsOccurrencesThatCannotBeKeptAsTheyAre() {
        DateTime[] kept = { Utc(2026, 5, 4, 12), Utc(2026, 5, 11, 12), Utc(2026, 5, 18, 12) };
        Item[] common = { Text("Form", "Appointment"), Text("Subject", "Review"), Text("AppointmentType", "3"), Text("Repeats", "1"), Text("ApptUNID", "7"),
            Text("Chair", "jane@example.com") };
        var builder = new NsfTestDatabase();
        builder.AddNote(common.Concat(Shown(kept, 30)).Append(Times("RepeatInstanceDates", kept)).Append(Text("RequiredAttendees", "john@example.com")));
        // Another version of 11 May, and a last occurrence with other people and two ends.
        DateTime other = Utc(2026, 5, 11, 15), last = Utc(2026, 5, 25, 12);
        builder.AddNote(common.Concat(Shown(new[] { other }, 30)).Append(Times("RepeatInstanceDates", kept[1])).Append(Text("RequiredAttendees", "john@example.com")));
        builder.AddNote(common.Append(Text("RequiredAttendees", "ada@example.com")).Append(Times("RepeatInstanceDates", last))
            .Append(Times("CalendarDateTime", last)).Append(Times("StartDateTime", last)).Append(Times("EndDateTime", last.AddHours(1), last.AddHours(2))));
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        Assert.Equal(kept.Append(last), Expand(document).Select(occurrence => occurrence.StartInstant.UtcDateTime));
        foreach (string code in new[] { "OCCURRENCE_LEFT_OUT", "OCCURRENCE_ATTENDEES", "CALENDAR_DATES_INCOMPLETE" })
            Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_" + code && item.Severity == OfficeDiagnosticSeverity.Warning);
    }

    [Fact]
    public void CancelsOneOccurrenceOfARepeatingMeeting() {
        var builder = new NsfTestDatabase();
        builder.AddNote(Notice("C").Append(Text("Repeats", "1")).Append(Times("RepeatInstanceDates", Utc(2026, 5, 4, 12))));
        builder.AddNote(Notice("I").Where(item => item.Name is not ("StartDateTime" or "EndDateTime")));
        using EmailStore store = Open(builder);
        List<EmailDocument> documents = store.EnumerateItems().Select(reference => store.ReadItem(reference).Document).ToList();

        EmailDocument cancellation = Assert.Single(documents, document => document.Appointment != null);
        Assert.NotNull(Assert.Single(cancellation.ToCalendar().Calendars[0].GetComponents("VEVENT")).GetFirstProperty("RECURRENCE-ID"));
        Assert.Equal("Notice: Review", Assert.Single(documents, document => document.Appointment == null).Subject);
        Assert.Single(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_NOTICE_WITHOUT_DATE");
    }

    [Theory]
    [InlineData("2026-05-04T23:59", "2026-05-05")]
    [InlineData("2026-05-05T23:59", "2026-05-06")]
    public void KeepsTheDaysOfARepeatingInvitationWithoutTimes(string lastMinute, string after) {
        DateTime start = Utc(2026, 5, 4, 8);
        var builder = new NsfTestDatabase();
        builder.AddNote(Notice("I").Where(item => item.Name is not ("AppointmentType" or "StartDateTime" or "EndDateTime")).Concat(new[] {
            Text("AppointmentType", "2"), Text("Repeats", "1"), Time("StartDateTime", start), Time("EndDateTime", Parse(lastMinute)),
            Times("RepeatDates", start, start.AddDays(7))
        }));
        using EmailStore store = Open(builder);

        ContentLineComponent entry = ReadSingle(store).ToCalendar().Calendars[0].GetComponents("VEVENT").First();

        Assert.Equal("20260504", entry.GetFirstProperty("DTSTART")!.Value);
        Assert.Equal(after.Replace("-", string.Empty), entry.GetFirstProperty("DTEND")!.Value);
    }

    [Fact]
    public void DoesNotGiveARepeatingTaskAStart() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Task"), Text("Subject", "Report"), Text("ApptUNID", "3"), Times("DueDateTime", Utc(2026, 5, 4, 8), Utc(2026, 5, 11, 8)) });
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        Assert.Null(document.Task!.Start);
        Assert.NotNull(document.Task.Due);
        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_TASK_START_ASSUMED" && item.LossKind != OfficeConversionLossKind.None);
    }

    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 1)]
    public void KeepsFilesOfOccurrencesThatDifferOnlyInTheirContent(bool isSame, int count) {
        byte[] first = { 1, 2, 3 }, second = isSame ? new byte[] { 1, 2, 3 } : new byte[] { 1, 2, 4 };
        using EmailStore store = OpenTwoOccurrences(builder => new[] { builder.AddFile("agenda.txt", first, 3) },
            builder => new[] { builder.AddFile("agenda.txt", second, 3), Body("Text") });

        Assert.Equal(count, ReadSingle(store).Attachments.Count(file => file.FileName == "agenda.txt"));
    }

    [Fact]
    public void ReportsContentOfAnOccurrenceThatIsMissing() {
        byte[] picture = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 1 };
        using (EmailStore same = OpenTwoOccurrences(_ => new[] { WithPicture(picture) }, _ => new[] { WithPicture(picture) })) {
            Assert.Single(ReadSingle(same).Attachments, file => file.IsInline);
            AssertNoWarnings(same);
        }
        using (EmailStore other = OpenTwoOccurrences(_ => new[] { Body("Text") }, _ => new[] { WithPicture(picture) })) {
            ReadSingle(other);
            Assert.Contains(other.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE");
        }
        using (EmailStore truncated = OpenTwoOccurrences(_ => new[] { Body("Text") }, _ => new[] { Number("$DocBytesTruncated", 5) })) {
            EmailStoreItem item = truncated.ReadItem(truncated.EnumerateItems().Single());
            Assert.True(item.ContentAvailability.IsPotentiallyPartial);
            Assert.Contains(truncated.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_MESSAGE_TRUNCATED");
        }
    }

    [Fact]
    public void ReportsDamagedFieldsAndOtherContentOfAChangedOccurrence() {
        var damaged = new Item("$AlarmTime", 0x0400, 0x0004, new byte[] { 1, 2, 3 });
        using (EmailStore store = OpenTwoOccurrences(_ => new[] { Body("Text") }, _ => new[] { Number("$Alarm", 1), damaged })) {
            ReadSingle(store);
            Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_FIELD_DAMAGED");
        }
        Item part = MimePart(2, string.Empty, "Content-Type: text/plain\r\n\r\n", "Text");
        using (EmailStore store = OpenTwoOccurrences(_ => new[] { Body("Text") }, _ => new[] { part, Body("Other text") })) {
            ReadSingle(store);
            Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE");
        }
    }

    [Fact]
    public void ReportsAnotherAttendeeWithoutAnAddress() {
        using EmailStore store = OpenTwoOccurrences(_ => new[] { Text("Chair", "jane@example.com"), Text("RequiredAttendees", "CN=John Roe/O=Example") },
            _ => new[] { Text("Chair", "jane@example.com"), Text("RequiredAttendees", "CN=Ada Roe/O=Example") }, type: "3");

        ReadSingle(store);

        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_OCCURRENCE_ATTENDEES");
    }

    [Fact]
    public void KeepsTheFoldersOfAllOccurrences() {
        DateTime[] starts = { Utc(2026, 5, 4, 12), Utc(2026, 5, 11, 12) };
        var builder = new NsfTestDatabase();
        uint[] notes = starts.Select(start => builder.AddNote(new[] { Text("Form", "Appointment"), Text("Subject", "Review"), Text("Repeats", "1"),
            Text("ApptUNID", "7"), Times("RepeatInstanceDates", start) }.Concat(Shown(new[] { start }, 30)))).ToArray();
        builder.AddFolder("Audits", notes);
        builder.AddFolder("Projects", new[] { notes[1] });
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        Assert.Equal(new[] { "Audits", "Projects" }, document.Properties["Nsf:Folders"]);
        Assert.Equal("Calendar", Assert.Single(store.Folders, folder => folder.ItemCount > 0).Name);
    }

    [Fact]
    public void ReadsATaskWithManyDatesOfDifferentLengths() {
        DateTime[] starts = Enumerable.Range(0, 1100).Select(index => Utc(2020, 1, 1).AddDays(3 * index)).ToArray();
        DateTime[] ends = starts.Select((start, index) => start.AddDays(1 + index % 2)).ToArray();
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Task"), Text("Subject", "Report"), Text("ApptUNID", "3"), Times("StartDateTime", starts), Times("DueDateTime", ends) });
        using EmailStore store = Open(builder);

        Assert.Equal(551, ReadSingle(store).ToCalendar().Calendars[0].GetComponents("VTODO").Count());
    }

    [Fact]
    public void ReportsWhatDiffersBetweenOccurrencesAndHasNoPlace() {
        using (EmailStore files = OpenTwoOccurrences(builder => new[] { Body("Text"), builder.AddFile("a.txt", new byte[] { 1 }, 1) },
            _ => new[] { Body("Other text") })) {
            ReadSingle(files);
            Assert.Contains(files.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_OCCURRENCE_FILES");
        }
        using (EmailStore day = OpenTwoOccurrences(_ => new[] { Body("Text") }, _ => Array.Empty<Item>(), secondType: "2")) {
            ReadSingle(day);
            Assert.Contains(day.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_ALL_DAY_UNCERTAIN");
        }
        Item location = Text("Location", string.Empty);
        using (EmailStore missing = OpenTwoOccurrences(_ => new[] { Body("Text") }, _ => new[] { location with { Flags = location.Flags | Placeholder } })) {
            ReadSingle(missing);
            Assert.Contains(missing.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE" && item.Message.Contains("Location"));
        }
    }

    [Fact]
    public void ReportsAnotherOrganizerWithoutAnAddress() {
        DateTime first = Utc(2026, 5, 4, 12), second = Utc(2026, 5, 11, 12);
        Item[] common = { Text("Form", "Appointment"), Text("Subject", "Review"), Text("AppointmentType", "3"), Text("Repeats", "1"), Text("ApptUNID", "7"),
            Text("RequiredAttendees", "john@example.com") };
        var builder = new NsfTestDatabase();
        foreach ((DateTime start, string chair) in new[] { (first, "jane@example.com"), (second, "CN=Ada Roe/O=Example") })
            builder.AddNote(common.Concat(Shown(new[] { start }, 30)).Append(Times("RepeatInstanceDates", start)).Append(Text("Chair", chair)));
        using EmailStore store = Open(builder);

        ReadSingle(store);

        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_OCCURRENCE_ATTENDEES");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HasNoFurtherOccurrenceWhenTheClockSkipsATime(bool omitSkipped) {
        // 2:30 on Sundays in the Eastern time zone, which has no such time on 8 March.
        DateTime[] starts = { Utc(2026, 3, 1, 7).AddMinutes(30), Utc(2026, 3, 8, 7).AddMinutes(30), Utc(2026, 3, 15, 6).AddMinutes(30) };
        using EmailStore store = OpenSeries(starts, Text("StartTimeZone", Eastern));

        IcsOccurrenceExpansionResult result = ReadSingle(store).ToCalendar().ExpandOccurrences(new DateTimeOffset(Utc(2026, 1, 1)), new DateTimeOffset(Utc(2027, 1, 1)),
            new IcsOccurrenceExpansionOptions { OmitSkippedLocalTimes = omitSkipped });

        Assert.Equal(starts, result.Occurrences.Select(occurrence => occurrence.StartInstant.UtcDateTime));
    }

    [Fact]
    public void SummarizesARepeatingEntryWhoseDatesAreOverTheLimit() {
        DateTime[] starts = Enumerable.Range(0, 200).Select(day => Utc(2026, 1, 5, 9).AddDays(day)).ToArray();
        DateTime moved = Utc(2027, 1, 5, 9);
        Item[] common = { Text("Form", "Appointment"), Text("Subject", "Review"), Text("Repeats", "1"), Text("ApptUNID", "1") };
        var builder = new NsfTestDatabase();
        builder.AddNote(common.Concat(Shown(starts, 30)).Append(Times("RepeatInstanceDates", starts)));
        builder.AddNote(common.Concat(Shown(new[] { moved }, 30)).Append(Times("RepeatInstanceDates", moved)));
        using EmailStore store = Open(builder, new EmailStoreReaderOptions { MaxDecodedPropertyBytes = 1000 });
        EmailStoreItemReference reference = Assert.Single(store.EnumerateItems());

        Assert.Equal("Review", store.ReadSummary(reference).Subject);
        Assert.Throws<OfficeLimitExceededException>(() => store.ReadItem(reference));
    }

    [Fact]
    public void KeepsUtcForATimeZoneWithoutAReadableName() {
        var builder = new NsfTestDatabase();
        builder.AddNote(Notice("I").Where(item => item.Name != "StartTimeZone").Append(Text("StartTimeZone", "Z=-1$DO=0$ZN=\u007F")));
        using EmailStore store = Open(builder);

        Assert.Equal(new DateTimeOffset(Utc(2026, 5, 4, 12)), ReadSingle(store).Appointment!.Start);
    }

    [Theory]
    [InlineData("Location", false)]
    [InlineData("Location", true)]
    [InlineData("NoticeType", false)]
    public void ReportsAFieldOfANoticeThatIsNotInTheDatabase(string name, bool isSummary) {
        var builder = new NsfTestDatabase();
        Item missing = Text(name, string.Empty);
        builder.AddNote(Notice("I").Where(item => item.Name != name).Append(missing with { Flags = missing.Flags | Placeholder }));
        using EmailStore store = Open(builder);
        EmailStoreItemReference reference = Assert.Single(store.EnumerateItems());

        if (isSummary) store.ReadSummary(reference);
        else Assert.Equal(1, store.ReadItem(reference).Document.Properties["Nsf:UnavailablePartCount"]);

        Assert.Single(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE" && item.Message.Contains(name));
    }

    [Fact]
    public void ReportsATruncatedNoticeWithADamagedField() {
        var builder = new NsfTestDatabase();
        builder.AddNote(Notice("I").Append(new Item("SequenceNum", 0x0300, Summary, new byte[3])), status: 0x0010);
        using EmailStore store = Open(builder);

        ReadSingle(store);

        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_FIELD_DAMAGED");
        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_MESSAGE_TRUNCATED");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void KeepsChangedOccurrencesOfAnEntryWithoutAnIdentity(bool hasUniversalId) {
        DateTime[] originals = { Utc(2026, 5, 4, 12), Utc(2026, 5, 11, 12), Utc(2026, 5, 18, 12) };
        DateTime[] starts = { originals[0], originals[1].AddHours(2), originals[2] };
        var builder = new NsfTestDatabase();
        for (int note = 0; note < 2; note++) {
            builder.AddNote(new[] { Text("Form", "Appointment"), Text("Subject", "Series"), Text("AppointmentType", "0"), Text("Repeats", "1"),
                Times("RepeatInstanceDates", originals) }.Concat(Shown(starts, 30)),
                universalId: hasUniversalId ? Enumerable.Range(1 + note, 16).Select(value => (byte)value).ToArray() : null);
        }

        string[] first = ReadIdentities(), second = ReadIdentities();

        Assert.Equal(first, second);
        Assert.Equal(2, first.Distinct().Count());
        if (hasUniversalId) Assert.Equal("0807060504030201100F0E0D0C0B0A09", first[0]);

        string[] ReadIdentities() {
            using EmailStore store = Open(builder);
            return store.EnumerateItems().Select(reference => {
                EmailDocument document = store.ReadItem(reference).Document;
                Assert.Equal(starts, Expand(document).Select(occurrence => occurrence.StartInstant.UtcDateTime));
                Assert.Single(document.Appointment!.Recurrence!.Exceptions);
                return Assert.Single(document.ToCalendar().Calendars[0].GetComponents("VEVENT").Select(item => item.GetFirstProperty("UID")!.Value).Distinct());
            }).ToArray();
        }
    }

    [Theory]
    // The text of the parent, of the occurrence with most dates and of the changed one; then the texts that they are read with.
    [InlineData("Parent", null, null, "Parent", "Parent", false)]
    [InlineData("Parent", null, "Changed", "Parent", "Changed", false)]
    [InlineData("Parent", "Entry", null, "Entry", "Entry", true)]
    [InlineData(null, "Entry", "Changed", "Entry", "Changed", false)]
    [InlineData(null, null, "Changed", null, "Changed", false)]
    public void KeepsTheTextsAndFilesOfAParentAndItsOccurrences(string? parent, string? entry, string? changed, string? expected, string? expectedChanged,
        bool leavesOutText) {
        // Each combination of the notes that have a file.
        for (int files = 0; files < 8; files++) {
            using EmailStore store = OpenWithParent((builder, note) => {
                string? text = new[] { parent, entry, changed }[note];
                var items = new List<Item>();
                if (text != null) items.Add(Body(text));
                if ((files >> note & 1) != 0) items.Add(builder.AddFile(note + ".txt", new[] { (byte)note }, 1));
                return items;
            });

            EmailDocument document = ReadSingle(store);

            Assert.Equal(expected, document.Body.Text?.Trim());
            Assert.Equal(Enumerable.Range(0, 3).Where(note => (files >> note & 1) != 0).Select(note => note + ".txt"),
                document.Attachments.Where(file => file.FileName != null).Select(file => file.FileName!).OrderBy(name => name, StringComparer.Ordinal));
            Assert.Equal(expectedChanged, document.ToCalendar().Calendars[0].GetComponents("VEVENT").Last().GetFirstProperty("DESCRIPTION")?.Value.Trim().Replace("\\n", ""));
            Assert.Equal(leavesOutText, store.Diagnostics.Any(item => item.Message.Contains("DESCRIPTION")));
            Assert.Equal(files != 0, store.ReadSummary(store.EnumerateItems().Single()).HasAttachments);
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void ReportsAnEncryptedNoteOfARepeatingEntry(int encrypted) {
        using EmailStore store = OpenWithParent((_, note) => new[] { note == encrypted ? new Item("$SealData", 0x0500, 0, new byte[] { 1 }) : Body("Text") });

        ReadSingle(store);

        Assert.Contains(store.Diagnostics, item => item.Code is "EMAIL_STORE_NSF_MESSAGE_ENCRYPTED" or "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE" &&
            item.Message.Contains("encrypted"));
    }

    [Fact]
    public void ReportsAnOccurrenceInAnotherTimeZone() {
        using EmailStore store = OpenTwoOccurrences(_ => new[] { Text("StartTimeZone", Eastern) }, _ => new[] { Text("StartTimeZone", India) });

        Assert.Equal(Utc(2026, 5, 18, 12), Expand(ReadSingle(store)).Last().StartInstant.UtcDateTime);

        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_OCCURRENCE_TIME_ZONE");
    }

    /// <summary>
    /// Every field that the projection reads for an entry, with what a parent that has it alone is reported for. The others have
    /// the reason why a parent can have them alone.
    /// </summary>
    private static readonly (string Field, string? Reported, string? Reason, Item[] Items)[] ParentFields = {
        ("Subject", "SUMMARY", null, new[] { Text("Subject", "Other") }),
        ("Topic", "SUMMARY", null, new[] { Text("Subject", string.Empty), Text("Topic", "Other") }),
        ("Location", "LOCATION", null, new[] { Text("Location", "Room 4") }),
        ("Room", "LOCATION", null, new[] { Text("Room", "CN=Room 4/O=Example") }),
        ("Categories", "CATEGORIES", null, new[] { Text("Categories", "Audits") }),
        ("Importance", "PRIORITY", null, new[] { Text("Importance", "1") }),
        ("OrgConfidential", "CLASS", null, new[] { Text("OrgConfidential", "1") }),
        ("BookFreeTime", "X-MICROSOFT-CDO-BUSYSTATUS", null, new[] { Text("BookFreeTime", "1") }),
        ("$BusyPriority", "X-MICROSOFT-CDO-BUSYSTATUS", null, new[] { Text("$BusyPriority", "2") }),
        ("_ViewIcon", "STATUS", null, new[] { Number("_ViewIcon", 81) }),
        ("AppointmentType", "X-OFFICEIMO-MEETING-STATUS", null, new[] { Text("AppointmentType", "3") }),
        ("NoticeType", "X-OFFICEIMO-RESPONSE-STATUS", null, new[] { Text("NoticeType", "A") }),
        ("ApptUNIDURL", "X-MICROSOFT-ONLINEMEETINGEXTERNALLINK", null, new[] { Text("ApptUNIDURL", "https://meet.example.com/4") }),
        ("$Alarm", "TRIGGER", null, new[] { Number("$Alarm", 1) }),
        ("$AlarmOffset", "TRIGGER", null, new[] { Number("$Alarm", 1), Number("$AlarmOffset", -15) }),
        ("$AlarmUnit", "TRIGGER", null, new[] { Number("$Alarm", 1), Number("$AlarmOffset", -1), Text("$AlarmUnit", "D") }),
        ("$AlarmTime", "TRIGGER", null, new[] { Number("$Alarm", 1), Time("$AlarmTime", Utc(2026, 5, 4, 11)) }),
        ("$AlarmDescription", "DESCRIPTION", null, new[] { Number("$Alarm", 1), Text("$AlarmDescription", "Leave") }),
        ("$AlarmDisabled", null, "It turns off a reminder, so there is none to lose.", new[] { Number("$Alarm", 1), Number("$AlarmDisabled", 1) }),
        ("Chair", "ORGANIZER", null, new[] { Text("AppointmentType", "3"), Text("Chair", "CN=Jane Doe/O=Example") }),
        ("From", "ORGANIZER", null, new[] { Text("AppointmentType", "3"), Text("Chair", "CN=Jane Doe/O=Example"), Text("From", "CN=Jane Doe/O=Example"), Text("INetFrom", "jane@example.com") }),
        ("INetFrom", "ORGANIZER", null, new[] { Text("AppointmentType", "3"), Text("Chair", "CN=Jane Doe/O=Example"), Text("From", "CN=Jane Doe/O=Example"), Text("INetFrom", "jane@example.com") }),
        ("RequiredAttendees", "ATTENDEE", null, new[] { Text("AppointmentType", "3"), Text("RequiredAttendees", "CN=John Roe/O=Example") }),
        ("INetRequiredNames", "ATTENDEE", null, new[] { Text("AppointmentType", "3"), Text("INetRequiredNames", "john@example.com") }),
        ("OptionalAttendees", "ATTENDEE", null, new[] { Text("AppointmentType", "3"), Text("OptionalAttendees", "john@example.com") }),
        ("INetOptionalNames", "ATTENDEE", null, new[] { Text("AppointmentType", "3"), Text("INetOptionalNames", "john@example.com") }),
        ("FYIAttendees", "ATTENDEE", null, new[] { Text("AppointmentType", "3"), Text("FYIAttendees", "john@example.com") }),
        ("INetFYINames", "ATTENDEE", null, new[] { Text("AppointmentType", "3"), Text("INetFYINames", "john@example.com") }),
        ("RequiredResources", "ATTENDEE", null, new[] { Text("AppointmentType", "3"), Text("RequiredResources", "CN=Projector/O=Example") }),
        ("Broadcast", "ATTENDEE", null, new[] { Text("AppointmentType", "3"), Text("RequiredAttendees", "john@example.com"), Text("Broadcast", "1") }),
        ("StartTimeZone", "TZID", null, new[] { Text("StartTimeZone", Eastern) }),
        ("EndTimeZone", "TZID", null, new[] { Text("EndTimeZone", Eastern) }),
        ("ApptUNID", null, "All notes of an entry have the same.", Array.Empty<Item>()),
        ("$Created", null, "Each note has its own.", new[] { Time("$Created", Utc(2025, 1, 1)) }),
        ("SequenceNum", null, "Counts the changes of its note.", new[] { Number("SequenceNum", 4) }),
        ("StartDateTime", null, "The dates of a parent are not in the calendar.", new[] { Time("StartDateTime", Utc(2026, 5, 4, 12)) }),
        ("StartDate", null, "The dates of a parent are not in the calendar.", new[] { Time("StartDate", Utc(2026, 5, 4, 12)) }),
        ("EndDateTime", null, "The dates of a parent are not in the calendar.", new[] { Time("EndDateTime", Utc(2026, 5, 4, 13)) }),
        ("EndDate", null, "The dates of a parent are not in the calendar.", new[] { Time("EndDate", Utc(2026, 5, 4, 13)) }),
        ("RepeatInstanceDates", null, "The dates of a parent are not in the calendar.", new[] { Time("RepeatInstanceDates", Utc(2026, 5, 4, 12)) }),
        ("RepeatDates", null, "The dates of a parent are not in the calendar.", Array.Empty<Item>())
    };

    [Fact]
    public void ReportsEveryValueThatOnlyTheParentHas() {
        foreach ((string field, string? reported, string? reason, Item[] items) in ParentFields) {
            Assert.True(reported == null != (reason == null), field);
            using EmailStore store = OpenWithParent((_, note) => note == 0 ? items : Array.Empty<Item>());

            ReadSingle(store);

            string? message = store.Diagnostics.SingleOrDefault(item => item.Message.StartsWith("The parent of", StringComparison.Ordinal))?.Message;
            Assert.True(reported == null ? message == null : message?.Contains(reported) == true, field + ": " + message);
        }
    }

    [Fact]
    public void KnowsEveryFieldThatIsReadForAnEntry() {
        var names = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        // A field can be read only when another one has a value or has none.
        foreach (Item[] items in ParentFields.Select(field => field.Items)) {
            var builder = new NsfTestDatabase();
            foreach (Item[] dates in new[] { Shown(new[] { Utc(2026, 5, 4, 12) }, 30).ToArray(), Array.Empty<Item>() })
                builder.AddNote(new[] { Text("Form", "Appointment") }.Concat(dates).Concat(items));
            var database = new NsfDatabase(new NsfSource(new MemoryStream(builder.ToArray())), _ => { }, default);
            NsfCalendarNote[] notes = database.EnumerateIdentifiers(() => { }, default).Select(identifier => {
                NsfNote note = NsfNote.Open(database, identifier, default)!;
                note.LoadItems(default);
                return new NsfCalendarNote(note, new NsfFields(note, int.MaxValue, default) { RequestedNames = names });
            }).ToArray();
            foreach (NsfCalendarNote entry in notes) {
                var projection = new NsfCalendarProjection(new[] { entry }, isTask: false, NsfCalendarMethod.None, int.MaxValue, (_, _, _) => { }, default);
                projection.Create();
                projection.FindParentValues(notes[1]);
            }
        }

        // A new field needs an entry in the list above, and with it a report or a reason.
        names.Remove(string.Empty);
        Assert.Equal(ParentFields.Select(field => field.Field).OrderBy(name => name, StringComparer.OrdinalIgnoreCase), names, StringComparer.OrdinalIgnoreCase);
    }

    [Fact]
    public void ReportsHtmlThatOnlyTheParentHas() {
        using EmailStore store = OpenWithParent((_, note) => note == 0
            ? new[] { MimePart(1, string.Empty, "Content-Type: text/html\r\n\r\n", "<p>Parent</p>") } : new[] { Body("Text") });

        ReadSingle(store);

        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE" && item.Message.Contains("X-ALT-DESC"));
    }

    [Theory]
    [InlineData(4, 20, false)]
    [InlineData(0, 0, false)]
    [InlineData(4, 17, true)]
    [InlineData(9, 20, true)]
    public void KeepsTheDayOfATaskAndReportsATime(int startHour, int dueHour, bool isReported) {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Task"), Text("Subject", "Report"), Time("StartDateTime", Utc(2026, 5, 4, startHour)), Time("DueDateTime", Utc(2026, 5, 8, dueHour)) });
        using EmailStore store = Open(builder);

        EmailDocument document = ReadSingle(store);

        Assert.Equal((Utc(2026, 5, 4), Utc(2026, 5, 8)), (document.Task!.Start!.Value.UtcDateTime, document.Task.Due!.Value.UtcDateTime));
        Assert.Equal(isReported, store.Diagnostics.Any(item => item.Code == "EMAIL_STORE_NSF_TIME_LEFT_OUT"));
    }

    [Fact]
    public void ReportsAReminderWithSeveralTimes() {
        using EmailStore store = OpenSeries(new[] { Utc(2026, 5, 4, 12), Utc(2026, 5, 11, 12) }, Number("$Alarm", 1),
            Times("$AlarmTime", Utc(2026, 5, 4, 11), Utc(2026, 5, 11, 11)));

        ReadSingle(store);

        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_ALARM_TIMES");
    }

    [Fact]
    public void ReportsAnOccurrenceWithoutADate() {
        var builder = new NsfTestDatabase();
        Item[] common = { Text("Form", "Appointment"), Text("Subject", "Review"), Text("Repeats", "1"), Text("ApptUNID", "7") };
        builder.AddNote(common.Concat(Shown(new[] { Utc(2026, 5, 4, 12) }, 30)));
        builder.AddNote(common.Append(Time("CalendarDateTime", Utc(2026, 5, 11, 12))));
        using EmailStore store = Open(builder);

        ReadSingle(store);

        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CALENDAR_DATES_INCOMPLETE");
    }

    [Theory]
    [InlineData("2", "0")]
    [InlineData("0", "2")]
    public void KeepsTheTimesOfASeriesWithTimedAndAllDayOccurrences(string type, string changed) {
        // Notes stores a day from 4:00 to 20:00. The changed occurrence is from 4:00 to 5:00.
        Item[] common = { Text("Form", "Appointment"), Text("Subject", "Fair"), Text("Repeats", "1"), Text("ApptUNID", "7") };
        DateTime[] days = { Utc(2026, 5, 4, 4), Utc(2026, 5, 11, 4) };
        var builder = new NsfTestDatabase();
        builder.AddNote(common.Concat(Shown(days, 960)).Append(Times("RepeatInstanceDates", days)).Append(Text("AppointmentType", type)));
        builder.AddNote(common.Concat(Shown(new[] { Utc(2026, 5, 18, 4) }, 60)).Append(Times("RepeatInstanceDates", Utc(2026, 5, 18, 4))).Append(Text("AppointmentType", changed)));
        using EmailStore store = Open(builder);

        IcsOccurrence[] occurrences = Expand(ReadSingle(store)).ToArray();

        Assert.Equal(days.Append(Utc(2026, 5, 18, 4)), occurrences.Select(occurrence => occurrence.StartInstant.UtcDateTime));
        Assert.Equal(Utc(2026, 5, 18, 5), occurrences[2].EndInstant.UtcDateTime);
        Assert.Contains(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_ALL_DAY_UNCERTAIN");
    }

    /// <summary>Opens an entry with a parent (0), a note with two dates (1) and a changed occurrence (2).</summary>
    private static EmailStore OpenWithParent(Func<NsfTestDatabase, int, IEnumerable<Item>> content) {
        Item[] common = { Text("Form", "Appointment"), Text("Subject", "Review"), Text("Repeats", "1"), Text("ApptUNID", "7"), Text("AppointmentType", "0") };
        DateTime[] kept = { Utc(2026, 5, 4, 12), Utc(2026, 5, 11, 12) };
        DateTime changed = Utc(2026, 5, 18, 12);
        var builder = new NsfTestDatabase();
        Item[] parent = content(builder, 0).ToArray();
        builder.AddNote(common.Where(item => !parent.Any(own => own.Name == item.Name)).Append(Times("RepeatDates", kept.Append(changed).ToArray())).Concat(parent));
        builder.AddNote(common.Concat(Shown(kept, 30)).Append(Times("RepeatInstanceDates", kept)).Concat(content(builder, 1)));
        builder.AddNote(common.Concat(Shown(new[] { changed.AddHours(1) }, 30)).Append(Times("RepeatInstanceDates", changed)).Concat(content(builder, 2)));
        return Open(builder);
    }

    private static Item WithPicture(byte[] picture) => RichText(Paragraph, Picture(picture, picture.Length));

    private static EmailStore OpenTwoOccurrences(Func<NsfTestDatabase, Item[]> first, Func<NsfTestDatabase, Item[]> second,
        string type = "0", string? secondType = null) {
        DateTime[] kept = { Utc(2026, 5, 4, 12), Utc(2026, 5, 11, 12) };
        Item[] common = { Text("Form", "Appointment"), Text("Subject", "Review"), Text("Repeats", "1"), Text("ApptUNID", "7") };
        var builder = new NsfTestDatabase();
        builder.AddNote(common.Concat(Shown(kept, 30)).Append(Times("RepeatInstanceDates", kept)).Append(Text("AppointmentType", type)).Concat(first(builder)));
        builder.AddNote(common.Concat(Shown(new[] { Utc(2026, 5, 18, 12) }, 30)).Append(Times("RepeatInstanceDates", Utc(2026, 5, 18, 12)))
            .Append(Text("AppointmentType", secondType ?? type)).Concat(second(builder)));
        return Open(builder);
    }

    private static Item[] Notice(string type) => new[] {
        Text("Form", "Notice"), Text("NoticeType", type), Text("Subject", "Notice: Review"), Text("Topic", "Review"), Text("AppointmentType", "3"),
        Text("ApptUNID", "44"), Text("From", "john@example.com"), Text("Chair", type is "I" or "U" or "C" ? "john@example.com" : "jane@example.com"), Text("SendTo", "jane@example.com"),
        Time("PostedDate", Utc(2026, 5, 1)), Time("DeliveredDate", Utc(2026, 5, 1)), Text("StartTimeZone", Eastern),
        Time("StartDateTime", Utc(2026, 5, 4, 12)), Time("EndDateTime", Utc(2026, 5, 4, 13)), Body("Text")
    };

    private static EmailStore OpenSeries(DateTime[] starts, params Item[] other) {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Appointment"), Text("Subject", "Series"), Text("AppointmentType", "0"), Text("Repeats", "1"),
            Text("ApptUNID", "1"), Times("RepeatInstanceDates", starts) }.Concat(Shown(starts, 30)).Concat(other));
        return Open(builder);
    }

    private static EmailStore Open(NsfTestDatabase builder, EmailStoreReaderOptions? options = null) =>
        EmailStore.Open(new MemoryStream(builder.ToArray()), "mail.nsf", options);

    private static EmailDocument ReadSingle(EmailStore store) {
        EmailStoreItemReference reference = Assert.Single(store.EnumerateItems());
        EmailDocument document = store.ReadItem(reference).Document;
        Assert.Equal(document.Subject, store.ReadSummary(reference).Subject);
        return document;
    }

    private static IEnumerable<IcsOccurrence> Expand(EmailDocument document) =>
        document.ToCalendar().ExpandOccurrences(new DateTimeOffset(2010, 1, 1, 0, 0, 0, TimeSpan.Zero), new DateTimeOffset(2035, 1, 1, 0, 0, 0, TimeSpan.Zero)).Occurrences;

    private static string Describe(IcsOccurrence occurrence) => string.Format(CultureInfo.InvariantCulture, "{0:yyyy-MM-dd HH:mm}-{1:HH:mm} {2}",
        occurrence.StartInstant.UtcDateTime, occurrence.EndInstant.UtcDateTime, occurrence.Component.GetFirstProperty("LOCATION")?.Value);

    private static void AssertNoWarnings(EmailStore store) =>
        Assert.DoesNotContain(store.Diagnostics, item => item.Severity != OfficeDiagnosticSeverity.Information);

    private static DateTime Parse(string text) => DateTime.Parse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal);

    private static DateTime Utc(int year, int month, int day, int hour = 0) => new(year, month, day, hour, 0, 0, DateTimeKind.Utc);
}
