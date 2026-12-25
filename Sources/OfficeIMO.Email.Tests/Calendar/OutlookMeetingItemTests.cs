using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Tests;

/// <summary>Meetings the way Outlook stores them in a calendar, turned into calendars and into messages about them.</summary>
public sealed class OutlookMeetingItemTests {
    private const string OmittedData = "EMAIL_COMPOSITION_CALENDAR_DATA_OMITTED";
    private const string OrganizerName = "/o=Example/ou=Exchange Administrative Group/cn=Recipients/cn=ann";
    private static readonly DateTimeOffset Start = new DateTimeOffset(2027, 1, 7, 9, 0, 0, TimeSpan.Zero);

    [Theory]
    [InlineData(OrganizerName, 3)]
    [InlineData(OrganizerName, 1)]
    [InlineData("/o=Example/cn=Recipients/cn=another-name", 3)]
    public void OrganizersOwnMeetingFindsTheOrganizerInItsListOfPeople(string rowName, int flags) {
        EmailDocument meeting = Load(OwnMeeting(rowName, flags, "ann@example.com"));

        Assert.Equal("ann@example.com", meeting.From!.Address);
        Assert.Equal("ann@example.com", meeting.Sender!.Address);
        Assert.Equal(OrganizerName, meeting.From.RawValue);
        AssertInvitesOnlyBob(meeting, isOrganizerMarked: flags == 3);
        AssertInvitesOnlyBob(Save(meeting, EmailFileFormat.OutlookMsg), isOrganizerMarked: flags == 3);

        // A mail store reads the same properties one by one.
        var stored = new EmailDocument { MessageClass = "IPM.Appointment" };
        foreach (MapiProperty property in meeting.MapiProperties) stored.MapiPropertyList.Add(property);
        foreach (EmailRecipient recipient in meeting.Recipients) stored.AddRecipient(recipient);
        AssertInvitesOnlyBob(EmailMapiProjection.Project(stored).Document, isOrganizerMarked: flags == 3);

        if (flags != 3) return;
        EmailDocument update = EmailComposer.MeetingUpdate(meeting).Document;
        Assert.Equal("bob@example.com", Assert.Single(update.Recipients).Address.Address);
        foreach (EmailFileFormat format in new[] { EmailFileFormat.Eml, EmailFileFormat.OutlookMsg }) AssertInvitesOnlyBob(Save(update, format), isOrganizerMarked: true);
    }

    [Fact]
    public void OrganizerWhoseAddressTheItemHasIsWritten() {
        EmailDocument source = OwnMeeting(OrganizerName, 3, null);
        source.MapiWritePatch.Set(new MapiPropertyKey<string>("PidTagSentRepresentingSmtpAddress", 0x5D02, MapiPropertyType.Unicode), "ann@example.com");

        AssertInvitesOnlyBob(Load(source), isOrganizerMarked: true);
    }

    [Theory]
    [InlineData(OrganizerName, 3, null)] // The row has no address either.
    [InlineData("/o=Example/cn=Recipients/cn=somebody-else", 1, "other@example.com")]
    public void OrganizerWithoutAnAddressIsReported(string rowName, int flags, string? address) {
        EmailDocument meeting = Load(OwnMeeting(rowName, flags, address));

        Assert.Equal(OrganizerName, meeting.From!.Address);
        Assert.Contains("EMAIL_ICALENDAR_ORGANIZER_ADDRESS_REQUIRED", Codes(meeting));
        Assert.Throws<OfficeConversionException>(() => EmailPortableContentExport.ToCalendar(meeting));
    }

    [Fact]
    public void QuotesAroundANameAreNotPartOfIt() {
        EmailDocument meeting = OwnMeeting(OrganizerName, 3, "ann@example.com");
        meeting.Appointment!.RequiredAttendees = "'Bob'";
        Assert.DoesNotContain("EMAIL_ICALENDAR_ATTENDEE_ADDRESS_REQUIRED", Codes(Load(meeting)));
        meeting.Appointment.RequiredAttendees = "'Bob'; 'Eve'";
        Assert.Contains("EMAIL_ICALENDAR_ATTENDEE_ADDRESS_REQUIRED", Codes(Load(meeting)));

        EmailDocument imported = Import("ATTENDEE;CN=\"'Bob'\":mailto:bob@example.com\nATTENDEE;CN=\"'eve@example.com'\":mailto:eve@example.com\n");
        Assert.Empty(imported.AnalyzeConversion(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }).NativeDiagnostics);
    }

    [Theory]
    [InlineData("'t Hooft", "'t Hooft")]
    [InlineData("Hooft '", "Hooft '")]
    [InlineData("''t Hooft'", "'t Hooft")]
    [InlineData("'O'Brien'", "O'Brien")]
    [InlineData("''Bob''", "Bob")]
    [InlineData("'Bob' and 'Eve'", "'Bob' and 'Eve'")]
    public void ApostropheOfANameIsPartOfIt(string name, string expected) {
        EmailDocument imported = Import("ATTENDEE;CN=\"" + name + "\":mailto:bob@example.com\n");
        Assert.Empty(imported.AnalyzeConversion(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }).NativeDiagnostics);

        EmailDocument stored = Save(imported, EmailFileFormat.OutlookMsg);

        Assert.Equal(expected, Assert.Single(stored.Recipients).Address.DisplayName);
        Assert.Equal("bob@example.com", stored.Recipients[0].Address.Address);
    }

    [Theory]
    [InlineData("'\"Bob\"'", "Bob")]
    [InlineData("' \"O'Brien\" '", "O'Brien")]
    [InlineData("' 'Bob' '", "' 'Bob' '")]
    [InlineData("\"'Bob\"", "'Bob")]
    [InlineData(" '", "'")]
    public void OnlyQuotesThatBelongTogetherAreTakenAway(string name, string expected) => Assert.Equal(expected, MsgAddressProjection.Unquote(name));

    [Fact]
    public void NameWithVeryManyQuotesIsCopiedOnce() {
        string quotes = new string('\'', 20000), name = quotes + "Bob" + quotes;
#if NET
        long before = GC.GetAllocatedBytesForCurrentThread();
        string result = MsgAddressProjection.Unquote(name);
        Assert.InRange(GC.GetAllocatedBytesForCurrentThread() - before, 0, 4L * name.Length);
#else
        string result = MsgAddressProjection.Unquote(name);
#endif
        Assert.Equal("Bob", result);
    }

    [Theory]
    [InlineData("0123456789abcdef.0123456789_ABCDEF-0123456789+0123456789.x=0123456789.0123456789abcdef", true)]
    [InlineData("0123456789..0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef0123456789", false)]
    [InlineData(".0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef0123456789", false)]
    [InlineData("0123456789 abcdef0123456789abcdef0123456789abcdef0123456789abcdef0123456789", false)]
    [InlineData("a 0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcde", false)]
    [InlineData("a\"0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcd\"", false)]
    [InlineData("0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef.", false)]
    public void AttendeeCanHaveALongAddress(string name, bool isValid) {
        string address = name + "@example.com";
        EmailDocument meeting = OwnMeeting(OrganizerName, 3, "ann@example.com");
        meeting.AddRecipient(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress(address, "Room")));
        meeting = Load(meeting);

        Assert.Equal(!isValid, Codes(meeting).Contains("EMAIL_ICALENDAR_ATTENDEE_ADDRESS_REQUIRED"));
        if (!isValid) return;
        EmailDocument received = Save(EmailComposer.MeetingUpdate(meeting).Document, EmailFileFormat.Eml);
        Assert.Contains(received.Recipients, recipient => recipient.Address.Address == address);
        Assert.Contains("mailto:" + address, Calendar(received).GetProperties("ATTENDEE").Select(property => property.Value));
        Assert.True(new EmailAddress(address).TryGetSmtpComparisonKey(out string? key));
        Assert.Equal(address, key);
    }

    [Theory]
    [InlineData("anna@example.com", false)]
    [InlineData("ANN@example.com", true)]
    public void SenderThatRepeatsTheOrganizerIsNoLoss(string sender, bool isRepeated) {
        EmailDocument imported = Import("ATTENDEE:mailto:bob@example.com\nX-MS-OLK-SENDER;CN=Ann:mailto:" + sender + "\n");

        Assert.Equal(isRepeated, imported.AnalyzeConversion(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }).NativeDiagnostics.Count == 0);
    }

    [Fact]
    public void MeetingWithoutItsIdentifierIsReported() {
        const string code = "EMAIL_COMPOSITION_MEETING_IDENTIFIER_MISSING";
        EmailDocument source = OwnMeeting(OrganizerName, 3, "ann@example.com");
        Assert.Empty(EmailComposer.MeetingUpdate(Load(source)).Diagnostics);
        source.MapiWritePatch.Remove(MapiKnownProperties.PidLid.GlobalObjectId).Remove(MapiKnownProperties.PidLid.CleanGlobalObjectId);
        EmailDocument meeting = Load(source);

        Assert.Equal(code, Assert.Single(EmailComposer.MeetingUpdate(meeting).Diagnostics).Code);
        Assert.Equal(code, Assert.Single(EmailComposer.MeetingCancellation(meeting).Diagnostics).Code);
        Assert.Equal(code, Assert.Single(EmailComposer.MeetingResponse(meeting, new EmailAddress("bob@example.com"), OutlookMeetingCommunicationKind.ResponseAccepted).Diagnostics).Code);
        meeting.Appointment!.Uid = "planning@example.com";
        Assert.Empty(EmailComposer.MeetingUpdate(meeting).Diagnostics);
    }

    [Fact]
    public void ChangedOccurrenceKeepsItsOwnTextUntilTheMeetingGetsANewOne() {
        EmailDocument series = Load(Series(changedTextIsStored: true));
        Assert.Equal(new[] { "Agenda", "Only today" }, Descriptions(series));

        EmailDocument update = EmailComposer.MeetingUpdate(series).Document;
        Assert.Equal(new[] { "Agenda", "Only today" }, Descriptions(update));
        // Outlook's format has the text of an occurrence only in an embedded item, which a message to attendees does not have.
        Assert.Contains("2027-01-14", Assert.Single(Losses(update), message => message.Contains("text of a changed occurrence")));
        byte[] message = new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report }).ToBytes(update, EmailFileFormat.OutlookMsg);
        Assert.Equal(new[] { "Agenda", "Agenda" }, Descriptions(new EmailDocumentReader().ReadDocument(message).Document));
        AssertNewTextIsForEveryOccurrence(series);
        Assert.Empty(Codes(EmailComposer.MeetingCancellation(series).Document));
        Assert.Empty(Codes(EmailComposer.MeetingResponse(series, new EmailAddress("bob@example.com"), OutlookMeetingCommunicationKind.ResponseAccepted).Document));
    }

    [Theory]
    [InlineData("eml")]
    [InlineData("ics")]
    public void ChangedOccurrenceKeepsItsOwnTextInEveryLaterUpdate(string format) {
        EmailDocument meeting = Load(Series(changedTextIsStored: true));
        for (int version = 1; version < 4; version++) {
            EmailCompositionResult update = EmailComposer.MeetingUpdate(meeting);
            Assert.DoesNotContain(update.Diagnostics, diagnostic => diagnostic.Code == OmittedData);
            meeting = format == "eml" ? Save(update.Document, EmailFileFormat.Eml)
                : Assert.Single(EmailPortableContentImport.FromCalendar(IcsDocument.Parse(EmailPortableContentExport.ToCalendar(update.Document).Document.ToIcs())).Value);
            Assert.Equal(new[] { "Agenda", "Only today" }, Descriptions(meeting));
        }
        AssertNewTextIsForEveryOccurrence(meeting);
        Assert.Single(Losses(meeting), message => message.Contains("changed occurrence"));
        Assert.Single(Losses(EmailComposer.MeetingUpdate(meeting).Document), message => message.Contains("changed occurrence"));
    }

    [Theory]
    [InlineData("RECURRENCE-ID:20270114T090000Z\nDTSTART:20270114T090000Z\nDTEND:20270114T100000Z\nDESCRIPTION:Only today\n", "Only today")]
    [InlineData("RECURRENCE-ID:20270114T090000Z\nDTSTART:20270115T090000Z\nDTEND:20270115T100000Z\nDESCRIPTION:\n", "")]
    [InlineData("RECURRENCE-ID:20270114T090000Z\nDTSTART:20270115T090000Z\nDTEND:20270115T100000Z\nX-ALT-DESC;FMTTYPE=text/html:<p>Only today</p>\n", "Only today")]
    [InlineData("RECURRENCE-ID:20270114T090000Z\nDTSTART:20270115T090000Z\nDTEND:20270115T100000Z\n", "Agenda")]
    public void OccurrenceOfACalendarSaysWhatIsDifferent(string lines, string expected) {
        EmailDocument series = Import("DESCRIPTION:Agenda\nRRULE:FREQ=WEEKLY;COUNT=3\nEND:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nDTSTAMP:20270101T080000Z\n" + lines);

        EmailCompositionResult update = EmailComposer.MeetingUpdate(series);

        Assert.Equal(new[] { "Agenda", expected }, Descriptions(update.Document));
        Assert.DoesNotContain(update.Diagnostics, diagnostic => diagnostic.Message.Contains("DESCRIPTION of"));
    }

    [Theory]
    [InlineData("RECURRENCE-ID:20270114T090000\nSEQUENCE:1\nDTSTART:20270114T090000Z\nDTEND:20270114T100000Z\nDESCRIPTION:Only today\n", "Only today")]
    [InlineData("RECURRENCE-ID:20270114T090000\nSEQUENCE:1\nDTSTART:20270115T090000Z\nDTEND:20270115T100000Z\nDESCRIPTION:Agenda\n", "Agenda")]
    [InlineData("RECURRENCE-ID:20270114T090000Z\nSEQUENCE:1\nSTATUS:CANCELLED\n", null)]
    public void OnlyTheLastVersionOfAnOccurrenceCounts(string lines, string? expected) {
        const string next = "END:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nDTSTAMP:20270101T080000Z\n";
        EmailDocument series = Import("DESCRIPTION:Agenda\nRRULE:FREQ=WEEKLY;COUNT=3\n" + next +
            "RECURRENCE-ID:20270114T090000Z\nDTSTART:20270114T090000Z\nDTEND:20270114T100000Z\nDESCRIPTION:Once\n" + next + lines);

        EmailCompositionResult update = EmailComposer.MeetingUpdate(series);

        Assert.Equal(expected == null ? new[] { "Agenda" } : new[] { "Agenda", expected }, Descriptions(update.Document));
        Assert.DoesNotContain(update.Diagnostics, diagnostic => diagnostic.Message.Contains("DESCRIPTION of"));
    }

    [Fact]
    public void ChangedOccurrenceKeepsItsOwnTextWhenTheSeriesBecomesAllDay() {
        EmailDocument update = EmailComposer.MeetingUpdate(Load(Series(changedTextIsStored: true))).Document;
        update.Appointment!.IsAllDay = true;
        Assert.Equal(new[] { "Agenda", "Only today" }, Descriptions(update));
    }

    [Fact]
    public void ChangedOccurrenceThatRepeatsTheTextOfItsSeriesHasNoneOfItsOwn() {
        EmailDocument series = Series(changedTextIsStored: true);
        series.Attachments[0].EmbeddedDocument!.Body.Html = "<p>Agenda</p>";
        EmailDocument update = EmailComposer.MeetingUpdate(Load(series)).Document;
        Assert.DoesNotContain(Losses(update), message => message.Contains("changed occurrence"));
        update.Body.Text = "New";
        Assert.Equal(new[] { "New", "New" }, Descriptions(update));
    }

    [Fact]
    public void ChangedOccurrenceThatACalendarCannotDescribeIsReported() {
        EmailDocument incomplete = Load(Series(changedTextIsStored: false));
        Assert.Contains("EMAIL_ICALENDAR_OPAQUE_RECURRENCE", Codes(incomplete));
        Assert.Contains(EmailComposer.MeetingUpdate(incomplete).Diagnostics, diagnostic => diagnostic.Code == OmittedData);
        EmailDocument cancelled = Series(changedTextIsStored: true);
        cancelled.Appointment!.Recurrence!.Exceptions[0].MeetingType = 7;
        Assert.Contains("EMAIL_ICALENDAR_OPAQUE_RECURRENCE", Codes(Load(cancelled)));
    }

    /// <summary>The organizer is known to Exchange, and only the list of people has the address, next to the mark of the organizer.</summary>
    private static EmailDocument OwnMeeting(string rowName, int flags, string? address) {
        var document = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg, OutlookItemKind = OutlookItemKind.Appointment, MessageClass = "IPM.Appointment", Subject = "Planning",
            From = new EmailAddress(OrganizerName, "Ann") { AddressType = "EX" },
            Appointment = new OutlookAppointment { Start = Start, End = Start.AddHours(1), MeetingStatus = 1, Uid = "planning@example.com" }
        };
        foreach (ushort id in new ushort[] { 0x5D01, 0x5D02 }) document.MapiWritePatch.Remove(new MapiPropertyKey<string>("SMTP", id, MapiPropertyType.Unicode));
        document.AddRecipient(Row(rowName, "Ann", "EX", flags));
        document.AddRecipient(Row("bob@example.com", "Bob", "SMTP", 0x201));
        if (address != null) document.Recipients[0].Address.RawValue = address;
        return document;
    }

    private static EmailRecipient Row(string address, string name, string type, int flags) {
        var recipient = new EmailRecipient(EmailRecipientKind.To, new EmailAddress(address, name) { AddressType = type });
        recipient.Mapi.Set(new MapiPropertyKey<int>("PidTagRecipientFlags", 0x5FFD, MapiPropertyType.Integer32), flags);
        return recipient;
    }

    /// <summary>Saves the item and gives the first row its SMTP address in PidTagSmtpAddress, where the writer repeats the other name.</summary>
    private static EmailDocument Load(EmailDocument source) {
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out string? error), error);
        const string row = "__recip_version1.0_#00000000/";
        byte[] address = Encoding.Unicode.GetBytes(source.Recipients[0].Address.RawValue ?? source.Recipients[0].Address.Address!);
        byte[] properties = (byte[])compound!.Streams[row + "__properties_version1.0"].Clone();
        for (int offset = 8; offset < properties.Length; offset += 16) {
            if (BitConverter.ToUInt32(properties, offset) == 0x39FE001F) BitConverter.GetBytes(address.Length + 2).CopyTo(properties, offset + 8);
        }
        bytes = OfficeCompoundFileWriter.Write(compound.Streams.Select(stream => new OfficeCompoundStream(stream.Key,
            stream.Key == row + "__substg1.0_39FE001F" ? address : stream.Key == row + "__properties_version1.0" ? properties : stream.Value)).ToArray());
        return new EmailDocumentReader().ReadDocument(bytes).Document;
    }

    /// <summary>A weekly series whose second occurrence was moved by an hour and has an item of its own.</summary>
    private static EmailDocument Series(bool changedTextIsStored) {
        EmailDocument series = OwnMeeting(OrganizerName, 3, "ann@example.com");
        series.Body.Text = "Agenda";
        series.Appointment!.Recurrence = new OutlookRecurrence {
            Frequency = OutlookRecurrenceFrequency.Weekly, PatternKind = OutlookRecurrencePatternKind.Week, DaysOfWeek = OutlookRecurrenceDays.Thursday,
            Start = new DateTime(2027, 1, 7, 10, 0, 0), Duration = TimeSpan.FromHours(1), TimeZoneId = "Europe/Warsaw",
            RangeKind = OutlookRecurrenceRangeKind.OccurrenceCount, OccurrenceCount = 3
        };
        DateTime original = new DateTime(2027, 1, 14, 10, 0, 0);
        series.Appointment.Recurrence.Exceptions.Add(new OutlookRecurrenceException {
            OriginalStart = original, Start = original.AddHours(1), End = original.AddHours(2), MeetingType = 1, HasExceptionalBody = true
        });
        var occurrence = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg, OutlookItemKind = OutlookItemKind.Appointment, MessageClass = "IPM.OLE.CLASS.{00061055-0000-0000-C000-000000000046}",
            Appointment = new OutlookAppointment { Start = Start.AddDays(7).AddHours(1), End = Start.AddDays(7).AddHours(2) }
        };
        occurrence.Body.Html = "<html><body><p>Only today</p></body></html>";
        occurrence.MapiWritePatch.Set(new MapiPropertyKey<DateTimeOffset>("PidLidExceptionReplaceTime", MapiPropertySets.Appointment, 0x8228, MapiPropertyType.Time),
            Start.AddDays(changedTextIsStored ? 7 : 14));
        series.AddAttachment(new EmailAttachment { FileName = "Planning", EmbeddedDocument = occurrence, IsHidden = true });
        return series;
    }

    private static EmailDocument Import(string lines) => Assert.Single(EmailPortableContentImport.FromCalendar(IcsDocument.Parse(("BEGIN:VCALENDAR\nPRODID:-//Example//EN\nVERSION:2.0\nMETHOD:REQUEST\nBEGIN:VEVENT\n" +
        "UID:event@example.com\nDTSTAMP:20270101T080000Z\nDTSTART:20270107T090000Z\nDTEND:20270107T100000Z\nSUMMARY:Planning\nORGANIZER;CN=Ann:mailto:ann@example.com\n" + lines +
        "END:VEVENT\nEND:VCALENDAR\n").Replace("\n", "\r\n"))).Value);

    private static EmailDocument Save(EmailDocument document, EmailFileFormat format) =>
        new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(document, format)).Document;

    private static void AssertInvitesOnlyBob(EmailDocument document, bool isOrganizerMarked) {
        ContentLineComponent item = Calendar(document);
        Assert.Equal("mailto:ann@example.com", item.GetFirstProperty("ORGANIZER")!.Value);
        // Without the mark, the organizer was added to the list like anybody else.
        Assert.Equal(isOrganizerMarked ? new[] { "mailto:bob@example.com" } : new[] { "mailto:ann@example.com", "mailto:bob@example.com" },
            item.GetProperties("ATTENDEE").Select(property => property.Value));
    }

    private static ContentLineComponent Calendar(EmailDocument document) => Assert.Single(EmailPortableContentExport.ToCalendar(document).Document.GetComponents("VEVENT"));

    private static string[] Descriptions(EmailDocument document) => EmailPortableContentExport.ToCalendar(document).Document.GetComponents("VEVENT")
        .Select(item => item.GetFirstProperty("DESCRIPTION")!.Value.Replace("\\n", string.Empty).Trim()).ToArray();

    private static void AssertNewTextIsForEveryOccurrence(EmailDocument series) {
        EmailCompositionResult update = EmailComposer.MeetingUpdate(series, "New");
        Assert.Equal(new[] { "New", "New" }, Descriptions(update.Document));
        Assert.Contains("DESCRIPTION of a changed occurrence", Assert.Single(update.Diagnostics, diagnostic => diagnostic.Code == OmittedData).Message);
    }

    private static string[] Losses(EmailDocument document) => document.AnalyzeConversion(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }).NativeDiagnostics
        .Where(diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None).Select(diagnostic => diagnostic.Message).ToArray();

    private static string[] Codes(EmailDocument document) => document.AnalyzeConversion(new EmailSaveOptions { Format = EmailFileFormat.Eml }).NativeDiagnostics
        .Select(diagnostic => diagnostic.Code).Where(code => code.StartsWith("EMAIL_ICALENDAR", StringComparison.Ordinal)).ToArray();
}
