using System.Reflection;

namespace OfficeIMO.Email.Tests;

/// <summary>Meeting messages made in code, read back the way each receiving program gets them.</summary>
public sealed class MeetingCompositionTests {
    private static readonly DateTimeOffset Sent = new DateTimeOffset(2027, 1, 4, 8, 0, 0, TimeSpan.Zero);
    private static readonly DateTimeOffset Start = new DateTimeOffset(2027, 1, 7, 10, 0, 0, TimeSpan.FromHours(1));
    private static readonly EmailAddress Ann = new EmailAddress("ann@example.com", "Ann");
    private static readonly EmailAddress Bob = new EmailAddress("bob@example.com", "Bob");

    [Theory]
    [InlineData("eml")]
    [InlineData("msg")]
    [InlineData("ics")]
    public void MessagesAboutAMeetingBelongTogether(string format) {
        EmailDocument request = Request("Agenda", new OutlookAppointment { Uid = "planning-1@example.com", Location = "Room 1", ReminderIsSet = true, ReminderDeltaMinutes = 15 });
        EmailDocument received = Through(request, format);
        EmailDocument update = EmailComposer.MeetingUpdate(received, options: At(1)).Document;
        update.Appointment!.Start = Start.AddDays(1);
        update.Appointment.End = Start.AddDays(1).AddHours(2);
        EmailDocument updated = Through(update, format);
        EmailDocument cancellation = EmailComposer.MeetingCancellation(updated, options: At(2)).Document;
        EmailDocument response = EmailComposer.MeetingResponse(updated, Bob, OutlookMeetingCommunicationKind.ResponseTentative, options: At(3)).Document;

        const string attendee = " ATTENDEE;ROLE=REQ-PARTICIPANT;CN=Bob;RSVP=TRUE:mailto:bob@example.com";
        Assert.Equal("METHOD:REQUEST UID:planning-1@example.com DTSTAMP:20270104T080000Z SUMMARY:Planning DESCRIPTION:Agenda DTSTART:20270107T090000Z DTEND:20270107T100000Z LOCATION:Room 1 SEQUENCE:0 " +
            "X-MICROSOFT-CDO-INTENDEDSTATUS:BUSY ORGANIZER;CN=Ann:mailto:ann@example.com" + attendee, Describe(received));
        Assert.Equal("METHOD:REQUEST UID:planning-1@example.com DTSTAMP:20270104T090000Z SUMMARY:Planning DESCRIPTION:Agenda DTSTART:20270108T090000Z DTEND:20270108T110000Z LOCATION:Room 1 SEQUENCE:1 " +
            "X-MICROSOFT-CDO-INTENDEDSTATUS:BUSY ORGANIZER;CN=Ann:mailto:ann@example.com" + attendee, Describe(updated));
        Assert.Equal("METHOD:CANCEL UID:planning-1@example.com DTSTAMP:20270104T100000Z SUMMARY:Planning DESCRIPTION:Agenda DTSTART:20270108T090000Z DTEND:20270108T110000Z LOCATION:Room 1 SEQUENCE:2 " +
            "STATUS:CANCELLED X-MICROSOFT-CDO-INTENDEDSTATUS:FREE ORGANIZER;CN=Ann:mailto:ann@example.com" + attendee, Describe(Through(cancellation, format)));
        Assert.Equal("METHOD:REPLY UID:planning-1@example.com DTSTAMP:20270104T110000Z SUMMARY:Planning DTSTART:20270108T090000Z DTEND:20270108T110000Z LOCATION:Room 1 SEQUENCE:1 " +
            "ORGANIZER;CN=Ann:mailto:ann@example.com ATTENDEE;PARTSTAT=TENTATIVE;CN=Bob:mailto:bob@example.com", Describe(Through(response, format)));
        Assert.Equal(new[] { "Planning", "Canceled: Planning", "Tentative: Planning" }, new[] { update, cancellation, response }.Select(message => message.Subject));
        // The request that was passed in is still the first version.
        Assert.Equal(0, received.Appointment!.Sequence);
        Assert.Equal(Start, received.Appointment.Start);
    }

    [Fact]
    public void OutlookGetsWhatItKeepsForAMeetingThatWasReceived() {
        EmailDocument request = Through(Request(), "msg");
        EmailDocument cancellation = Through(EmailComposer.MeetingCancellation(request).Document, "msg");
        EmailDocument response = Through(EmailComposer.MeetingResponse(request, Bob, OutlookMeetingCommunicationKind.ResponseAccepted).Document, "msg");

        // MS-OXOCAL 3.1.4.6.1, 3.1.4.9 and 3.1.4.8.
        Assert.Equal("IPM.Schedule.Meeting.Request 3 1 2 InitialRequest", State(request));
        Assert.Equal("IPM.Schedule.Meeting.Canceled 7 0 0 ", State(cancellation));
        Assert.Equal("IPM.Schedule.Meeting.Resp.Pos  2  ", State(response));
        Assert.Equal(request.Appointment!.CleanGlobalObjectId, cancellation.Appointment!.CleanGlobalObjectId);
        Assert.Equal(request.Appointment.GlobalObjectId, response.Appointment!.GlobalObjectId);
        Assert.Equal("ann@example.com", Assert.Single(response.Recipients).Address.Address);

        static string State(EmailDocument message) => string.Join(" ", message.MessageClass, message.Appointment!.MeetingStatus, message.Appointment.BusyStatus,
            message.MeetingCommunication!.IntendedBusyStatus, message.MeetingCommunication.RequestType);
    }

    [Fact]
    public void MeetingWithoutAUidGetsOneThatStaysAndCanBePassedOn() {
        var appointment = new OutlookAppointment { Start = Start };
        EmailDocument first = EmailComposer.MeetingRequest(Ann, "Planning", appointment).Document;
        string? uid = first.Appointment!.Uid;

        Assert.False(string.IsNullOrEmpty(uid));
        Assert.Null(appointment.Uid);
        Assert.NotEqual(uid, EmailComposer.MeetingRequest(Ann, "Planning", appointment).Document.Appointment!.Uid);
        first.AddRecipient(EmailRecipientKind.To, Bob);
        foreach (string format in new[] { "eml", "msg", "ics" }) Assert.Equal(uid, Through(first, format).Appointment!.Uid);

        // Only the UID and the number of the last version were kept.
        var kept = new OutlookAppointment { Start = Start, Uid = uid, Sequence = 2 };
        EmailDocument later = EmailComposer.MeetingRequest(Ann, "Planning", kept).Document;
        Assert.Equal(OutlookMeetingRequestTypes.FullUpdate, later.MeetingCommunication!.RequestType);
        Assert.Equal(first.Appointment.CleanGlobalObjectId, later.Appointment!.CleanGlobalObjectId);
        // An identifier of Outlook is its own UID (MS-OXCICAL 2.1.3.1.1.20.26).
        const string native = "040000008200E00074C5B7101A82E00800000000A0B0C0D0E0F0D001000000000000000010000000000102030405060708090A0B0C0D0E0F";
        Assert.Equal(native, BitConverter.ToString(new OutlookAppointment { Uid = native }.GlobalObjectId!).Replace("-", ""));
    }

    [Fact]
    public void MailWithoutADescriptionSaysInItsTextWhatTheMeetingIsAbout() {
        EmailDocument request = Request();
        EmailDocument read = Through(request, "eml");

        Assert.Equal("You are invited to a meeting.\n\nSubject: Planning\nWhen: Thursday, 7 January 2027 10:00 - 11:00 (UTC+01:00)\nOrganizer: Ann", Text(read));
        Assert.Null(request.Body.Text);
        Assert.DoesNotContain("DESCRIPTION", Describe(read), StringComparison.Ordinal);

        EmailDocument update = EmailComposer.MeetingUpdate(read).Document;
        update.Appointment!.IsAllDay = true;
        update.Appointment.Start = new DateTimeOffset(2027, 1, 11, 0, 0, 0, TimeSpan.Zero);
        update.Appointment.End = new DateTimeOffset(2027, 1, 13, 0, 0, 0, TimeSpan.Zero);
        update.Appointment.Location = "Room 2";
        Assert.Equal("This meeting has been updated.\n\nSubject: Planning\nWhen: Monday, 11 January 2027 - Tuesday, 12 January 2027 (all day)\nWhere: Room 2\nOrganizer: Ann", Text(Through(update, "eml")));
        Assert.StartsWith("This meeting has been canceled.\n", Text(Through(EmailComposer.MeetingCancellation(read).Document, "eml")), StringComparison.Ordinal);
        Assert.StartsWith("Bob has declined this meeting.\n",
            Text(Through(EmailComposer.MeetingResponse(read, Bob, OutlookMeetingCommunicationKind.ResponseDeclined).Document, "eml")), StringComparison.Ordinal);

        // A message that was read without a text is written as it was.
        Assert.Null(Through(Through(request, "msg"), "eml").Body.Text);
    }

    [Fact]
    public void SeriesSaysHowItRepeatsAndKeepsItsOccurrences() {
        EmailDocument request = Request(appointment: new OutlookAppointment {
            Recurrence = new OutlookRecurrence {
                Frequency = OutlookRecurrenceFrequency.Weekly, PatternKind = OutlookRecurrencePatternKind.Week, DaysOfWeek = OutlookRecurrenceDays.Thursday, Interval = 2,
                Start = new DateTime(2027, 1, 7, 10, 0, 0), Duration = TimeSpan.FromHours(1), TimeZoneId = "Europe/Warsaw",
                RangeKind = OutlookRecurrenceRangeKind.OccurrenceCount, OccurrenceCount = 10
            }
        });
        request.Appointment!.Recurrence!.DeletedOccurrenceDates.Add(new DateTime(2027, 2, 4));

        Assert.Contains("\nWhen: Thursday, 7 January 2027 10:00 - 11:00 (Europe/Warsaw)\nRepeats: every 2 weeks, 10 times\n", Text(Through(request, "eml")), StringComparison.Ordinal);
        EmailDocument update = EmailComposer.MeetingUpdate(Through(request, "msg")).Document;
        update.Appointment!.Recurrence!.DeletedOccurrenceDates.Add(new DateTime(2027, 1, 21));

        string[] before = Occurrences(request), after = Occurrences(Through(update, "msg"));
        Assert.Equal(9, before.Length);
        Assert.Equal("2027-01-21T09:00:00", Assert.Single(before.Except(after)));
    }

    [Fact]
    public void ResponseIsAboutTheOccurrenceThatWasMoved() {
        IcsDocument request = IcsDocument.Parse(("BEGIN:VCALENDAR\nPRODID:-//Example//EN\nVERSION:2.0\nMETHOD:REQUEST\nBEGIN:VEVENT\nUID:series@example.com\nDTSTAMP:20270101T080000Z\nSEQUENCE:3\n" +
            "RECURRENCE-ID:20270107T090000Z\nDTSTART:20270108T120000Z\nDTEND:20270108T130000Z\nSUMMARY:Planning\nORGANIZER:mailto:ann@example.com\nATTENDEE;RSVP=TRUE:mailto:bob@example.com\nEND:VEVENT\nEND:VCALENDAR\n").Replace("\n", "\r\n"));
        EmailDocument message = Assert.Single(EmailPortableContentImport.FromCalendar(request).Value);

        EmailDocument response = EmailComposer.MeetingResponse(message, Bob, OutlookMeetingCommunicationKind.ResponseAccepted).Document;

        foreach (string format in new[] { "eml", "msg", "ics" }) {
            ContentLineComponent written = Assert.Single(ToCalendar(Through(response, format)).GetComponents("VEVENT"));
            Assert.Equal("series@example.com 20270107T090000Z 3", string.Join(" ", new[] { "UID", "RECURRENCE-ID", "SEQUENCE" }.Select(name => written.GetFirstProperty(name)?.Value)));
        }
    }

    [Fact]
    public void UpdateOfAnInvitationFromAServiceLeavesOutWhatIsNoLongerTrue() {
        const string calendar = "BEGIN:VCALENDAR\nPRODID:-//Example//EN\nVERSION:2.0\nMETHOD:REQUEST\nBEGIN:VEVENT\nUID:event@example.com\nDTSTAMP:20270101T080000Z\nDTSTART:20270107T090000Z\nDTEND:20270107T100000Z\n" +
            "SUMMARY:Planning\nCLASS:PRIVATE\nORGANIZER;CN=Ann:mailto:ann@example.com\nATTENDEE;PARTSTAT=ACCEPTED;CN=Bob:mailto:bob@example.com\nATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;CN=Cid:mailto:cid@example.com\nEND:VEVENT\nEND:VCALENDAR\n";
        EmailDocument invitation = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(("From: Ann <ann@example.com>\nTo: bob@example.com, cid@example.com\nMessage-ID: <1@example.com>\n" +
            "Subject: Invitation: Planning @ Thu 7 Jan 2027 (bob@example.com)\nMIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=m\n\n--m\nContent-Type: multipart/alternative; boundary=a\n\n" +
            "--a\nContent-Type: text/plain\n\nThursday 7 Jan 2027, 10am\n--a\nContent-Type: text/html\n\n<b>Thursday 7 Jan 2027, 10am</b>\n--a\nContent-Type: text/calendar; method=REQUEST; charset=utf-8\n\n" + calendar + "--a--\n" +
            "--m\nContent-Type: application/ics; name=invite.ics\nContent-Disposition: attachment; filename=invite.ics\n\n" + calendar + "--m\nContent-Type: text/plain\nContent-Disposition: attachment; filename=agenda.txt\n\nAgenda\n--m--\n").Replace("\n", "\r\n"))).Document;

        EmailDocument update = Through(EmailComposer.MeetingUpdate(invitation, options: At(0)).Document, "eml");
        Assert.Empty(EmailComposer.MeetingCancellation(invitation).Document.Attachments);

        Assert.Equal("Planning", update.Subject);
        Assert.StartsWith("This meeting has been updated.", update.Body.Text, StringComparison.Ordinal);
        Assert.Null(update.Body.Html);
        Assert.Equal("agenda.txt", Assert.Single(update.Attachments, attachment => attachment.FileName != null).FileName);
        Assert.Equal("<1@example.com>", update.MessageMetadata.InternetReferences);
        string written = Describe(update);
        // Bob accepted another time.
        Assert.DoesNotContain("PARTSTAT", written, StringComparison.Ordinal);
        Assert.Contains("CN=Bob;RSVP=TRUE", written, StringComparison.Ordinal);
        Assert.Contains("CLASS:PRIVATE", ToCalendar(update).ToIcs(), StringComparison.Ordinal);
    }

    [Fact]
    public void ComposerRefusesOrReportsWhatCannotWork() {
        EmailDocument request = Request();
        EmailDocument response = EmailComposer.MeetingResponse(request, Bob, OutlookMeetingCommunicationKind.ResponseAccepted).Document;
        Assert.Throws<ArgumentException>(() => EmailComposer.MeetingRequest(Ann, "Planning", new OutlookAppointment()));
        Assert.Throws<ArgumentException>(() => EmailComposer.MeetingUpdate(new EmailDocument()));
        Assert.Throws<ArgumentException>(() => EmailComposer.MeetingUpdate(response));
        Assert.Throws<ArgumentException>(() => EmailComposer.MeetingResponse(EmailComposer.MeetingCancellation(request).Document, Bob, OutlookMeetingCommunicationKind.ResponseAccepted));
        Assert.Throws<ArgumentOutOfRangeException>(() => EmailComposer.MeetingResponse(request, Bob, OutlookMeetingCommunicationKind.Cancellation));

        Assert.Equal("EMAIL_COMPOSITION_ATTENDEE_NOT_INVITED", Assert.Single(EmailComposer.MeetingResponse(request, new EmailAddress("eve@example.com"),
            OutlookMeetingCommunicationKind.ResponseAccepted).Diagnostics).Code);
        request.From = new EmailAddress("/o=Example/cn=ann", "Ann", "EX");
        EmailCompositionResult unresolved = EmailComposer.MeetingResponse(request, Bob, OutlookMeetingCommunicationKind.ResponseAccepted);
        Assert.Equal("EMAIL_COMPOSITION_UNRESOLVED_ADDRESS", Assert.Single(unresolved.Diagnostics).Code);
        Assert.Empty(unresolved.Document.Recipients);
    }

    /// <summary>A property that is added later and not copied would be missing from every update.</summary>
    [Fact]
    public void CopyOfAnAppointmentHasEveryPropertyAndSharesNothingThatCanChange() {
        var source = new OutlookAppointment { Uid = "copy@example.com" };
        Fill(source);
        Compare(source, source.Clone(), "OutlookAppointment");

        static void Fill(object target) {
            foreach (PropertyInfo property in Properties(target)) {
                Type type = Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType;
                if (property.Name is "Uid" or "GlobalObjectId" or "CleanGlobalObjectId" or "StateDecoded") continue;
                if (type == typeof(OutlookReminder)) Fill(property.GetValue(target)!);
                else if (type == typeof(IList<DateTime>)) ((IList<DateTime>)property.GetValue(target)!).Add(new DateTime(2027, 1, 2));
                else if (type == typeof(IList<OutlookRecurrenceException>)) ((IList<OutlookRecurrenceException>)property.GetValue(target)!).Add(Filled(new OutlookRecurrenceException()));
                else if (type == typeof(IList<OutlookTimeZoneRule>)) ((IList<OutlookTimeZoneRule>)property.GetValue(target)!).Add(Filled(new OutlookTimeZoneRule()));
                else if (property.GetSetMethod(nonPublic: true) != null) property.SetValue(target, Create(type));
            }
        }

        static T Filled<T>(T value) where T : class {
            Fill(value);
            return value;
        }

        static object Create(Type type) => type == typeof(string) ? "text" : type == typeof(int) ? 3 : type == typeof(ushort) ? (ushort)3 : type == typeof(bool) ? true :
            type == typeof(byte[]) ? new byte[] { 1, 2 } : type == typeof(DateTime) ? new DateTime(2027, 1, 3) : type == typeof(TimeSpan) ? TimeSpan.FromHours(3) :
            type == typeof(DateTimeOffset) ? new DateTimeOffset(2027, 1, 3, 0, 0, 0, TimeSpan.Zero) : type.IsEnum ? Enum.ToObject(type, 1) :
            type == typeof(EmailAddress) ? new EmailAddress("copy@example.com", "Copy") { AddressType = "SMTP" } : type == typeof(OutlookTimeZoneTransition) ? new OutlookTimeZoneTransition(0, 3, 0, 5, 2, 0) :
            Filled(Activator.CreateInstance(type)!);

        static void Compare(object expected, object actual, string path) {
            foreach (PropertyInfo property in Properties(expected)) {
                object? left = property.GetValue(expected), right = property.GetValue(actual);
                string name = path + "." + property.Name;
                Assert.True(left != null && right != null, name + " is not filled or not copied.");
                if (left is string or OutlookTimeZoneTransition || left!.GetType().IsValueType) {
                    Assert.True(left.Equals(right), name + " differs.");
                    continue;
                }
                Assert.False(ReferenceEquals(left, right), name + " is shared.");
                if (left is System.Collections.IEnumerable list) {
                    object[] items = list.Cast<object>().ToArray(), copies = ((System.Collections.IEnumerable)right!).Cast<object>().ToArray();
                    Assert.Equal(items.Length, copies.Length);
                    for (int index = 0; index < items.Length; index++) {
                        if (items[index].GetType().IsValueType) Assert.Equal(items[index], copies[index]);
                        else Compare(items[index], copies[index], name);
                    }
                } else Compare(left, right!, name);
            }
        }

        static IEnumerable<PropertyInfo> Properties(object value) => value.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(property => property.GetIndexParameters().Length == 0 && property.Name != "RawValue");
    }

    private static EmailDocument Request(string? text = null, OutlookAppointment? appointment = null) {
        appointment ??= new OutlookAppointment();
        appointment.Start = Start;
        appointment.End = Start.AddHours(1);
        EmailDocument request = EmailComposer.MeetingRequest(Ann, "Planning", appointment, text, At(0)).Document;
        request.AddRecipient(EmailRecipientKind.To, Bob);
        return request;
    }

    private static EmailCompositionOptions At(int hours) => new EmailCompositionOptions { Date = Sent.AddHours(hours) };

    private static EmailDocument Through(EmailDocument message, string format) => format == "ics"
        ? Assert.Single(EmailPortableContentImport.FromCalendar(ToCalendar(message)).Value)
        : new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(message, format == "msg" ? EmailFileFormat.OutlookMsg : EmailFileFormat.Eml)).Document;

    private static IcsDocument ToCalendar(EmailDocument message) => IcsDocument.Parse(EmailPortableContentExport.ToCalendar(message).Document.ToIcs());

    private static string Text(EmailDocument message) => message.Body.Text!.Replace("\r\n", "\n").TrimEnd();

    private static string[] Occurrences(EmailDocument message) => ToCalendar(message).ExpandOccurrences(Sent, Sent.AddYears(1)).Occurrences
        .Select(value => value.StartInstant.UtcDateTime.ToString("s")).ToArray();

    /// <summary>The calendar a program gets, without extensions only this library reads and the busy state every message has.</summary>
    private static string Describe(EmailDocument message) {
        IcsDocument calendar = ToCalendar(message);
        ContentLineComponent item = Assert.Single(calendar.GetComponents("VEVENT"));
        return "METHOD:" + calendar.Calendars[0].GetFirstProperty("METHOD")!.Value + string.Concat(item.Properties
            .Where(property => !property.Name.StartsWith("X-OFFICEIMO", StringComparison.Ordinal) && property.Name is not ("CLASS" or "TRANSP" or "X-MICROSOFT-CDO-BUSYSTATUS" or
                "X-MICROSOFT-CDO-OWNER-CRITICAL-CHANGE" or "X-MICROSOFT-CDO-ATTENDEE-CRITICAL-CHANGE"))
            .Select(property => " " + property.Name + string.Concat(property.Parameters.Select(parameter => ";" + parameter.Name + "=" + string.Join(",", parameter.Values))) + ":" + property.Value));
    }
}
