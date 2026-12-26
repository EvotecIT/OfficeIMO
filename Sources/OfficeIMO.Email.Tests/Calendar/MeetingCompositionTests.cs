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
        EmailDocument update = received.CreateMeetingUpdate(options: At(1)).Document;
        update.Appointment!.Start = Start.AddDays(1);
        update.Appointment.End = Start.AddDays(1).AddHours(2);
        EmailDocument updated = Through(update, format);
        EmailDocument cancellation = updated.CreateMeetingCancellation(options: At(2)).Document;
        EmailDocument response = updated.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.ResponseTentative, options: At(3)).Document;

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
        EmailDocument cancellation = Through(request.CreateMeetingCancellation().Document, "msg");
        EmailDocument response = Through(request.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.ResponseAccepted).Document, "msg");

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
        EmailDocument first = EmailDocument.CreateMeetingRequest(Ann, "Planning", appointment).Document;
        string? uid = first.Appointment!.Uid;

        Assert.False(string.IsNullOrEmpty(uid));
        Assert.Null(appointment.Uid);
        Assert.NotEqual(uid, EmailDocument.CreateMeetingRequest(Ann, "Planning", appointment).Document.Appointment!.Uid);
        first.AddRecipient(EmailRecipientKind.To, Bob);
        foreach (string format in new[] { "eml", "msg", "ics" }) Assert.Equal(uid, Through(first, format).Appointment!.Uid);

        // Only the UID and the number of the last version were kept.
        var kept = new OutlookAppointment { Start = Start, Uid = uid, Sequence = 2 };
        EmailDocument later = EmailDocument.CreateMeetingRequest(Ann, "Planning", kept).Document;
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

        EmailDocument update = read.CreateMeetingUpdate().Document;
        update.Appointment!.IsAllDay = true;
        update.Appointment.Start = new DateTimeOffset(2027, 1, 11, 0, 0, 0, TimeSpan.Zero);
        update.Appointment.End = new DateTimeOffset(2027, 1, 13, 0, 0, 0, TimeSpan.Zero);
        update.Appointment.Location = "Room 2";
        Assert.Equal("This meeting has been updated.\n\nSubject: Planning\nWhen: Monday, 11 January 2027 - Tuesday, 12 January 2027 (all day)\nWhere: Room 2\nOrganizer: Ann", Text(Through(update, "eml")));
        Assert.StartsWith("This meeting has been canceled.\n", Text(Through(read.CreateMeetingCancellation().Document, "eml")), StringComparison.Ordinal);
        Assert.StartsWith("Bob has declined this meeting.\n",
            Text(Through(read.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.ResponseDeclined).Document, "eml")), StringComparison.Ordinal);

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
        EmailDocument update = Through(request, "msg").CreateMeetingUpdate().Document;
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

        EmailDocument response = message.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.ResponseAccepted).Document;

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

        EmailDocument update = Through(invitation.CreateMeetingUpdate(options: At(0)).Document, "eml");
        Assert.Empty(invitation.CreateMeetingCancellation().Document.Attachments);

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

    [Theory]
    [InlineData("CONFERENCE;VALUE=URI;LABEL=Join:https://example.com/meet?id=1&k=2", "https://example.com/meet?id=1&k=2")]
    [InlineData("CONFERENCE;VALUE=URI;FEATURE=PHONE:tel:+1-412-555-0123", "tel:+1-412-555-0123")]
    [InlineData("URL:https://example.com/event/", "https://example.com/event/")]
    [InlineData("ATTACH;FILENAME=Agenda:https://example.com/file", "https://example.com/file")]
    [InlineData("X-GOOGLE-CONFERENCE:https://example.com/abc", "https://example.com/abc")]
    [InlineData("X-MICROSOFT-ONLINEMEETINGINFORMATION:{\\\"JoinUrl\\\":\\\"https:\\/\\/example.com\\/join\\\"}", "https://example.com/join")]
    public void UpdateKeepsTheLinksOfTheCalendar(string line, string link) {
        // The mail text has the link beside the old time, and the description does not have it.
        EmailDocument invitation = Invitation("Agenda. Thursday 10am. Join: " + link, "DESCRIPTION:Agenda\n" + line + "\n");

        EmailCompositionResult result = invitation.CreateMeetingUpdate();
        EmailDocument update = Through(result.Document, "eml");

        Assert.Empty(result.Diagnostics);
        Assert.Equal("Agenda\n\n" + link, Text(update));
        Assert.Contains("DESCRIPTION:Agenda\\n\\n" + link + " ", Describe(update), StringComparison.Ordinal);
        Assert.Equal("New agenda\n\n" + link, Text(invitation.CreateMeetingUpdate("New agenda").Document));
        // It is there only once in the update after that, and nobody joins a cancelled meeting.
        Assert.Equal(Text(update), Text(update.CreateMeetingUpdate().Document));
        Assert.Equal("Agenda", Text(invitation.CreateMeetingCancellation().Document));
    }

    [Fact]
    public void UpdateKeepsLinksThatOnlyTheCalendarHasAndNamesWhatItCannotKeep() {
        EmailDocument invitation = Invitation("Agenda", "DESCRIPTION:Agenda\nCONFERENCE;VALUE=URI:https://example.com/meet\nLOCATION:https://example.com/room\nURL:https://example.com/room\nCONTACT:Eve\nATTACH:https://example.com/meet\nATTACH:cid:plan\n",
            "<html><body><p>Agenda</p></body></html>");

        EmailCompositionResult result = invitation.CreateMeetingUpdate();

        Assert.Equal("Agenda\n\nhttps://example.com/meet", Text(result.Document));
        Assert.Equal("<html><body><p>Agenda</p><p><a href=\"https://example.com/meet\">https://example.com/meet</a></p></body></html>", result.Document.Body.Html!.Trim());
        EmailDiagnostic omitted = Assert.Single(result.Diagnostics);
        Assert.Equal("EMAIL_COMPOSITION_CALENDAR_DATA_OMITTED", omitted.Code);
        Assert.EndsWith(": CONTACT, ATTACH.", omitted.Message, StringComparison.Ordinal);
        Assert.Empty(invitation.CreateMeetingCancellation().Diagnostics);
    }

    [Fact]
    public void UpdateKeepsTheHtmlDescriptionOfTheCalendar() {
        EmailDocument invitation = Invitation("Thursday 10am", "X-ALT-DESC;FMTTYPE=text/html:<p>Agenda <a href=\"https://example.com/a\">file</a></p>\n");

        EmailDocument update = invitation.CreateMeetingUpdate().Document;

        Assert.Equal("<p>Agenda <a href=\"https://example.com/a\">file</a></p>", update.Body.Html);
        Assert.StartsWith("Agenda file", Text(update), StringComparison.Ordinal);
    }

    private const string Teams = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_a%40thread.v2/0?context=%7b%22Tid%22%3a%221%22%7d";

    [Theory]
    [InlineData("text", Teams)]
    [InlineData("html", Teams)]
    [InlineData("rtf", Teams)]
    [InlineData("rtf-property", Teams)]
    [InlineData("location", "https://us02web.zoom.us/j/123?pwd=a.1")]
    [InlineData("calendar", Teams)]
    [InlineData("calendar", "https://meet.example.com/room-1")]
    [InlineData("ics", "https://meet.example.com/room-1")]
    [InlineData("SkypeTeamsMeetingUrl", Teams)]
    [InlineData("OnlineMeetingExternalLink", "https://meet.example.com/room-1")]
    [InlineData("PidLidNetShowUrl", "https://meet.example.com/room-1")]
    public void LinkToJoinIsThereOnceInEveryLaterVersion(string place, string link) {
        EmailDocument request = place switch {
            "calendar" => Invitation("Agenda. Join: " + link, "DESCRIPTION:Agenda\nCONFERENCE;VALUE=URI:" + link + "\n"),
            "ics" => Assert.Single(EmailPortableContentImport.FromCalendar(ToCalendar(Invitation("Agenda", "DESCRIPTION:Agenda\nCONFERENCE;VALUE=URI:" + link + "\n"))).Value),
            "text" => Request("Agenda (join: " + link + ")."),
            "location" => Request("Agenda", new OutlookAppointment { Location = link }),
            _ => Request("Agenda")
        };
        if (place == "html") {
            request.Body.Text = null;
            request.Body.Html = "<p>Agenda. <a href='" + link + "'>Join</a></p>";
        }
        if (place.StartsWith("rtf", StringComparison.Ordinal)) {
            request.Body.Text = null;
            request.Body.Rtf = "{\\rtf1\\ansi Agenda" + (place == "rtf" ? " " + link : "") + "\\par}";
            if (place != "rtf") place = "SkypeTeamsMeetingUrl";
        }
        if (place is "SkypeTeamsMeetingUrl" or "OnlineMeetingExternalLink")
            request.Mapi.Set(new MapiPropertyKey<string>(place, MapiPropertySets.PublicStrings, place, MapiPropertyType.Unicode), link);
        if (place == "PidLidNetShowUrl") {
            request.Mapi.Set(new MapiPropertyKey<int>("PidLidConferencingType", MapiPropertySets.Appointment, 0x8241, MapiPropertyType.Integer32), 1);
            request.Mapi.Set(new MapiPropertyKey<string>(place, MapiPropertySets.Appointment, 0x8248, MapiPropertyType.Unicode), link);
        }
        // Only the calendar of the ICS file has the link, so MSG would not take it.
        EmailDocument stored = place == "ics" ? request : Through(request, "msg");

        EmailDocument same = stored.CreateMeetingUpdate().Document;
        AssertHasLinkOnce(same, link);
        if (same.Body.Html != null) Assert.Equal(1, Count(System.Net.WebUtility.HtmlDecode(same.Body.Html), "href=" + (place == "html" ? "'" : "\"") + link));
        foreach (string format in new[] { "eml", "msg", "ics" }) {
            EmailCompositionResult first = stored.CreateMeetingUpdate("New agenda");
            Assert.Empty(first.Diagnostics);
            AssertHasLinkOnce(first.Document, link);
            EmailDocument saved = Through(first.Document, format);
            AssertHasLinkOnce(saved, link);
            AssertHasLinkOnce(saved.CreateMeetingUpdate().Document, link);
            EmailCompositionResult second = saved.CreateMeetingUpdate("Last agenda");
            Assert.Empty(second.Diagnostics);
            AssertHasLinkOnce(Through(second.Document, format), link);
            Assert.StartsWith("Last agenda", Text(second.Document), StringComparison.Ordinal);
            Assert.DoesNotContain("New agenda", Text(second.Document), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void NewTextLeavesOutLinksOfTheOldTextAndNamesThem() {
        EmailDocument request = Request("Agenda: https://example.com/a. Thursday 10am. Join " + Teams + " or call tel:+1-412-555-0123, see <https://example.com/b>");

        EmailCompositionResult result = request.CreateMeetingUpdate("New agenda, https://example.com/b");

        Assert.Equal("New agenda, https://example.com/b\n\n" + Teams, Text(result.Document));
        EmailDiagnostic omitted = Assert.Single(result.Diagnostics);
        Assert.Equal("EMAIL_COMPOSITION_CALENDAR_DATA_OMITTED", omitted.Code);
        Assert.EndsWith(": https://example.com/a, tel:+1-412-555-0123.", omitted.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(Teams, "https://us02web.zoom.us/j/123")]
    [InlineData("https://meet.example.com/room-1", "https://us02web.zoom.us/j/123")]
    [InlineData("https://meet.example.com/room-1", "https://meet.example.com/room-2")]
    public void NewTextWithAnotherLinkToJoinReplacesTheOldOne(string old, string link) {
        EmailDocument request = Invitation("Agenda", "DESCRIPTION:Agenda\nCONFERENCE;VALUE=URI:" + old + "\nATTACH:https://files.example.com/plan\n");

        EmailCompositionResult result = request.CreateMeetingUpdate("Join " + link);

        Assert.Equal("Join " + link + "\n\nhttps://files.example.com/plan", Text(result.Document));
        Assert.EndsWith(": " + old + ".", Assert.Single(result.Diagnostics).Message, StringComparison.Ordinal);
        Assert.DoesNotContain(old, ToCalendar(result.Document).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
        // The text can also be changed in the draft.
        EmailDocument draft = request.CreateMeetingUpdate().Document;
        EmailDocument saved = Through(draft, "msg");
        draft.Body.Text = saved.Body.Text = "Join " + link;
        foreach (EmailDocument changed in new[] { draft, saved, Through(saved, "msg") })
            Assert.DoesNotContain(old, ToCalendar(changed).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("eml")]
    [InlineData("msg")]
    [InlineData("ics")]
    public void LinkToJoinOfANewTextIsTheOneToReplaceNextTime(string format) {
        const string room = "https://meet.example.com/room-";
        EmailDocument request = Invitation("Agenda", "DESCRIPTION:Agenda\nCONFERENCE;VALUE=URI:" + room + "1\n");
        EmailDocument changed = request.CreateMeetingUpdate().Document;
        changed.Body.Text = "Join " + room + "2";

        foreach (EmailDocument second in new[] { request.CreateMeetingUpdate("Join " + room + "2").Document, changed }) {
            EmailDocument saved = Through(second, format);
            Assert.Contains("X-MICROSOFT-ONLINEMEETINGEXTERNALLINK:" + room + "2\r\n", ToCalendar(saved).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
            // The text of an item that Outlook saved can be changed too.
            EmailDocument edited = Through(second, format);
            edited.Body.Text = "Join " + room + "3";
            foreach (EmailDocument third in new[] { saved.CreateMeetingUpdate("Join " + room + "3").Document }.Concat(format == "msg" ? new[] { Through(edited, "msg") } : new EmailDocument[0])) {
                Assert.Equal("Join " + room + "3", Text(third));
                string calendar = ToCalendar(Through(third, format)).ToIcs().Replace("\r\n ", "");
                Assert.Contains("X-MICROSOFT-ONLINEMEETINGEXTERNALLINK:" + room + "3\r\n", calendar, StringComparison.Ordinal);
                Assert.DoesNotContain(room + "2", calendar, StringComparison.Ordinal);
            }
        }
    }

    [Fact]
    public void EveryLinkOfAMeetingWithVeryManyIsKeptOnce() {
        string[] links = Enumerable.Range(0, 1500).Select(index => "https://files.example.com/plan-" + index).ToArray();
        string lines = string.Concat(links.Concat(links).Select(link => "ATTACH:" + link + "\n"));

        EmailDocument update = Invitation("Agenda", "DESCRIPTION:Agenda\n" + lines, "<p>Agenda</p>").CreateMeetingUpdate().Document;

        Assert.Equal("Agenda\n\n" + string.Join("\n\n", links), Text(update));
    }

    [Theory]
    [InlineData("https://meet.example.com/agenda.pdf")]
    [InlineData("https://meet.example.com/files/agenda")]
    [InlineData("https://meet.example.com/")]
    public void OtherLinkOfTheSameServerDoesNotReplaceTheOneToJoin(string link) {
        const string join = "https://meet.example.com/room-1";
        EmailDocument request = Invitation("Agenda", "DESCRIPTION:Agenda\nCONFERENCE;VALUE=URI:" + join + "\n");

        EmailDocument update = request.CreateMeetingUpdate("See " + link).Document;

        Assert.Equal("See " + link + "\n\n" + join, Text(update));
        Assert.Contains(":" + join + "\r\n", ToCalendar(Through(update, "msg")).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("{0}", null)]
    [InlineData("Room 5; {0}", "Room 5")]
    [InlineData("{0} / Room 5", "Room 5")]
    [InlineData("Room 5 ({0}), 2nd floor", "Room 5, 2nd floor")]
    [InlineData("Room 5; {0}; Room 6", "Room 5; Room 6")]
    [InlineData("Online: {0}, Room A-1", "Online, Room A-1")]
    [InlineData("Room 5; {0}; {0}; Room 6", "Room 5; Room 6")]
    [InlineData("({0}) [<{0}>] Room 5: {0} {0}, 2nd floor", "Room 5, 2nd floor")]
    [InlineData("Room 5 {0} https://maps.example.com/5", "Room 5 https://maps.example.com/5")]
    public void NewTextWithAnotherLinkToJoinTakesTheOldOneOutOfThePlace(string location, string? expected) {
        const string link = "https://us02web.zoom.us/j/123";
        EmailDocument request = Request("Agenda", new OutlookAppointment { Location = location.Replace("{0}", Teams) });

        EmailCompositionResult result = request.CreateMeetingUpdate("Join " + link);

        Assert.Equal(expected, result.Document.Appointment!.Location);
        Assert.EndsWith(": " + Teams + ".", Assert.Single(result.Diagnostics).Message, StringComparison.Ordinal);
        Assert.DoesNotContain(Teams, ToCalendar(result.Document).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
        // A text that keeps the link, or has none, leaves the place alone.
        Assert.Equal(request.Appointment!.Location, request.CreateMeetingUpdate("New agenda").Document.Appointment!.Location);
        Assert.Equal(request.Appointment.Location, request.CreateMeetingUpdate("Join " + Teams + " or " + link).Document.Appointment!.Location);
    }

    [Theory]
    [InlineData("eml", "CONFERENCE;VALUE=URI:{0}\n", "{0}", "")]
    [InlineData("msg", "CONFERENCE;VALUE=URI:{0}\n", "Room 5; {0}", "Room 5")]
    [InlineData("ics", "CONFERENCE;VALUE=URI:{0}\n", "Room 5; {0}", "Room 5")]
    [InlineData("msg", "", "Room 5; {0}", "Room 5")]
    public void TextChangedInTheDraftTakesTheOldLinkOutOfThePlace(string format, string lines, string location, string expected) {
        const string old = "https://us02web.zoom.us/j/123", link = "https://us02web.zoom.us/j/456";
        EmailDocument draft = Invitation("Agenda", ("DESCRIPTION:Agenda\nLOCATION:" + location.Replace(";", "\\;") + "\n" + lines).Replace("{0}", old)).CreateMeetingUpdate().Document;
        string? inherited = draft.Appointment!.Location;
        draft.Body.Text = "Join " + link;

        EmailDocument saved = Through(draft, format);

        Assert.Equal(expected, saved.Appointment!.Location ?? "");
        string calendar = ToCalendar(saved).ToIcs().Replace("\r\n ", "");
        Assert.Contains("\r\nX-MICROSOFT-ONLINEMEETINGEXTERNALLINK:" + link + "\r\n", calendar, StringComparison.Ordinal);
        Assert.DoesNotContain(old, calendar, StringComparison.Ordinal);
        Assert.Empty(SaveFindings(draft, format));
        // The draft is still the one the caller has, and the next version starts from what was sent.
        Assert.Equal(inherited, draft.Appointment.Location);
        Assert.Equal(expected, draft.CreateMeetingUpdate().Document.Appointment!.Location ?? "");
        Assert.Equal(expected, draft.CreateMeetingCancellation().Document.Appointment!.Location ?? "");
    }

    [Theory]
    [InlineData("eml")]
    [InlineData("msg")]
    [InlineData("ics")]
    public void PlaceStaysWhenTheChangedTextDoesNotReplaceItsLink(string format) {
        const string old = "https://us02web.zoom.us/j/123", link = "https://us02web.zoom.us/j/456";
        const string place = "DESCRIPTION:Agenda {1}\nLOCATION:Room 5\\; {0}\nCONFERENCE;VALUE=URI:{0}\n";
        // The place was changed by hand, so it stays, and the save says that it does not fit the text.
        Check("", draft => { draft.Appointment!.Location = "Room 6; " + old; draft.Body.Text = "Join " + link; }, "Room 6; " + old, link, isUnclear: true);
        Check("", draft => { draft.Appointment!.Location = "Room 6"; draft.Body.Text = "Join " + link; }, "Room 6", link, isUnclear: false);
        // Another link was in the text from the start. It only counts when the old one is taken out, and then nobody knows why.
        Check(link, draft => draft.Body.Text = "New agenda " + link, "Room 5; " + old, old, isUnclear: false);
        Check(old + " " + link, draft => draft.Body.Text = "Agenda " + link, "Room 5; " + old, old, isUnclear: true);
        Check("", draft => draft.Body.Text = "New agenda", "Room 5; " + old, old, isUnclear: false);
        Check("", draft => draft.Body.Text = "Join " + old + " or " + link, "Room 5; " + old, old, isUnclear: false);

        void Check(string text, Action<EmailDocument> change, string location, string joins, bool isUnclear) {
            EmailDocument draft = Invitation("Agenda " + text, place.Replace("{0}", old).Replace("{1}", text)).CreateMeetingUpdate().Document;
            change(draft);
            EmailDocument saved = Through(draft, format);
            Assert.Equal(location, saved.Appointment!.Location);
            Assert.Contains("\r\nX-MICROSOFT-ONLINEMEETINGEXTERNALLINK:" + joins + "\r\n", ToCalendar(saved).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
            Assert.Equal(isUnclear ? new[] { "EMAIL_CALENDAR_JOIN_LINK_UNCLEAR None" } : Array.Empty<string>(), SaveFindings(draft, format));
        }
    }

    [Theory]
    [InlineData("eml", "CONFERENCE;VALUE=URI:{0}\n", "Room 5; {0}", "Room 5")]
    [InlineData("msg", "CONFERENCE;VALUE=URI:{0}\n", "Room 5; {0}", "Room 5")]
    [InlineData("tnef", "CONFERENCE;VALUE=URI:{0}\n", "{0}", "")]
    [InlineData("eml", "", "Room 5; {0}", "Room 5")]
    [InlineData("msg", "", "Room 5; {0}", "Room 5")]
    public void TextChangedInALoadedInvitationTakesTheOldLinkOutOfThePlace(string source, string lines, string location, string expected) {
        const string old = "https://us02web.zoom.us/j/123", link = "https://us02web.zoom.us/j/456";
        EmailDocument invitation = Invitation("Agenda", ("DESCRIPTION:Agenda\nLOCATION:" + location.Replace(";", "\\;") + "\n" + lines).Replace("{0}", old));
        if (source != "eml") invitation = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(invitation,
            source == "msg" ? EmailFileFormat.OutlookMsg : EmailFileFormat.Tnef)).Document;
        string loaded = location.Replace("{0}", old);
        Assert.Equal(loaded, invitation.Appointment!.Location);
        Assert.Equal(loaded, Save("eml").Appointment!.Location);

        invitation.Body.Text = "Join " + link;

        foreach (string format in new[] { "eml", "msg" }) {
            EmailDocument saved = Save(format);
            Assert.Equal(expected, saved.Appointment!.Location ?? "");
            string calendar = ToCalendar(saved).ToIcs().Replace("\r\n ", "");
            Assert.Contains("\r\nX-MICROSOFT-ONLINEMEETINGEXTERNALLINK:" + link + "\r\n", calendar, StringComparison.Ordinal);
            Assert.DoesNotContain(old, calendar, StringComparison.Ordinal);
        }
        Assert.Equal(loaded, invitation.Appointment.Location);

        // A loaded message also has metadata that the other format has no place for, which is not what this is about.
        EmailDocument Save(string format) => new EmailDocumentReader().ReadDocument(new EmailDocumentWriter(
            new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report }).ToBytes(invitation, format == "msg" ? EmailFileFormat.OutlookMsg : EmailFileFormat.Eml)).Document;
    }

    // What Safe Links makes of the address of Teams. The rest names the person who got the message.
    private const string SafeTeams = "https://eur01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fteams.microsoft.com%2Fl%2Fmeetup-join%2F19%253ameeting_a%2540thread.v2%2F0%3Fcontext%3D%257b%2522Tid%2522%253a%25221%2522%257d&data=05%7C02%7Cbob%40example.com%7C0&sdata=x%3D&reserved=0";

    [Theory]
    [InlineData("text", "msg")]
    [InlineData("text", "eml")]
    [InlineData("html", "msg")]
    [InlineData("declared", "msg")]
    [InlineData("declared", "eml")]
    public void LinkRewrittenBySafeLinksIsTheLinkToJoin(string place, string format) {
        string html = "<p>Agenda <a href=\"" + SafeTeams.Replace("&", "&amp;") + "\">Join</a></p>";
        EmailDocument invitation = Invitation("Agenda, join <" + SafeTeams + ">.",
            "DESCRIPTION:Agenda\\, join <" + SafeTeams + ">.\n" + (place == "declared" ? "X-MICROSOFT-SKYPETEAMSMEETINGURL:" + Teams + "\n" : ""), place == "text" ? null : html);
        if (format == "msg") invitation = Through(invitation, "msg");

        // The link is there already, so nothing is added.
        EmailDocument same = invitation.CreateMeetingUpdate().Document;
        Assert.DoesNotContain(Teams, same.Body.Text!, StringComparison.Ordinal);
        Assert.DoesNotContain(Teams, same.Body.Html ?? "", StringComparison.Ordinal);
        // The others get the link of the meeting and not the one that was made for Bob.
        EmailCompositionResult changed = invitation.CreateMeetingUpdate("New agenda");
        Assert.Equal("New agenda\n\n" + Teams, Text(changed.Document));
        Assert.Empty(changed.Diagnostics);
    }

    // URL Defense keeps characters apart from the address: "JSUl" is "%%%" and "JTNhJQ" is "%3a%".
    [Theory]
    [InlineData("19*3ameeting_x*40thread.v2/0?context=*7b", "JSUl", "19%3ameeting_x%40thread.v2/0?context=%7b")]
    [InlineData("19**Bmeeting_x*40thread.v2/0", "JTNhJQ", "19%3ameeting_x%40thread.v2/0")]
    [InlineData("19:meeting_x@thread.v2/0", "", "19:meeting_x@thread.v2/0")]
    [InlineData("19*3ameeting_x*40thread.v2/0", "JSUl", null)]
    [InlineData("19*3ameeting_x*40thread.v2/0", "JQ", null)]
    [InlineData("19*3ameeting_x*40thread.v2/0", "?", null)]
    [InlineData("19*3ameeting_x**", "JSUl", null)]
    [InlineData("19*3ameeting_x***0", "JSUl", null)]
    [InlineData("**A/19", "Li4", null)]
    public void LinkRewrittenByUrlDefenseIsReadWholeOrNotAtAll(string written, string kept, string? expected) {
        const string address = "https://teams.microsoft.com/l/meetup-join/";
        string link = "https://urldefense.com/v3/__" + address + written + "__;" + kept + "!!Key!Sign$";

        EmailCompositionResult result = Request("See " + link).CreateMeetingUpdate("New agenda");

        Assert.Equal(expected == null ? "New agenda" : "New agenda\n\n" + address + expected, Text(result.Document));
        if (expected == null) Assert.Contains(link, Assert.Single(result.Diagnostics).Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Room 5; {0}", Teams, "https://us02web.zoom.us/j/456", "Room 5")]
    [InlineData("Room 5; {0}", SafeTeams, "https://us02web.zoom.us/j/456", "Room 5")]
    [InlineData("Room 5; {0}", "https://us02web.zoom.us/j/456", SafeTeams, "Room 5")]
    [InlineData("Room 5; {0}", Teams, SafeTeams, null)]
    public void TextWithARewrittenLinkChangesThePlaceLikeTheLinkBehindIt(string location, string old, string link, string? expected) {
        location = location.Replace("{0}", old);
        EmailDocument invitation = Through(Request("Agenda", new OutlookAppointment { Location = location }), "msg");

        Assert.Equal(expected ?? location, invitation.CreateMeetingUpdate("Join " + link).Document.Appointment!.Location);
        invitation.Body.Text = "Join " + link;
        foreach (string format in new[] { "eml", "msg" }) {
            EmailDocument saved = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report })
                .ToBytes(invitation, format == "msg" ? EmailFileFormat.OutlookMsg : EmailFileFormat.Eml)).Document;
            Assert.Equal(expected ?? location, saved.Appointment!.Location);
            if (expected != null) Assert.Contains((link == SafeTeams ? "X-MICROSOFT-SKYPETEAMSMEETINGURL:" + Teams : "X-MICROSOFT-ONLINEMEETINGEXTERNALLINK:" + link) + "\r\n",
                ToCalendar(saved).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
        }
    }

    [Theory]
    [InlineData("https://eur01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fwww.example.com%2Fnews&data=05")]
    [InlineData("https://eur01.safelinks.protection.outlook.com.example.net/?url=https%3A%2F%2Fteams.microsoft.com%2Fl%2Fmeetup-join%2F1%2F0")]
    [InlineData("https://eur01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fteams.microsoft.com%2Fl%2Fmeetup-join%2F1%22%3E%3Cb%3E")]
    public void RewrittenLinkToSomethingElseIsNoLinkToJoin(string link) {
        EmailCompositionResult result = Request("See " + link).CreateMeetingUpdate("New agenda");

        Assert.Equal("New agenda", Text(result.Document));
        Assert.EndsWith(": " + link + ".", Assert.Single(result.Diagnostics).Message, StringComparison.Ordinal);
    }

    private static string[] SaveFindings(EmailDocument draft, string format) => (format == "ics"
        ? EmailPortableContentExport.ToCalendar(draft).Diagnostics.Select(item => item.Code + " " + item.LossKind)
        : new EmailDocumentWriter().Write(draft, Stream.Null, format == "msg" ? EmailFileFormat.OutlookMsg : EmailFileFormat.Eml).Diagnostics.Select(item => item.Code + " " + item.LossKind))
        .Where(finding => finding.Contains("LINK")).ToArray();

    [Theory]
    [InlineData("https://teams.microsoft.com/l/channel/19%3aabc/General")]
    [InlineData("https://zoom.us/rec/share/abc")]
    [InlineData("https://meet.google.com/about")]
    [InlineData("https://example.com/?next=https://us02web.zoom.us/j/123")]
    public void LinkThatOnlyLooksLikeOneToJoinIsNamed(string link) {
        EmailCompositionResult result = Request("See " + link).CreateMeetingUpdate("New agenda");

        Assert.Equal("New agenda", Text(result.Document));
        Assert.EndsWith(": " + link + ".", Assert.Single(result.Diagnostics).Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("SkypeTeamsMeetingUrl", Teams, "X-MICROSOFT-SKYPETEAMSMEETINGURL")]
    [InlineData("OnlineMeetingExternalLink", "https://meet.example.com/room-1", "X-MICROSOFT-ONLINEMEETINGEXTERNALLINK")]
    public void LinkOfAnOutlookItemIsWrittenIntoItsCalendarAndBack(string property, string link, string name) {
        var key = new MapiPropertyKey<string>(property, MapiPropertySets.PublicStrings, property, MapiPropertyType.Unicode);
        EmailDocument request = Request("Agenda");
        request.Mapi.Set(key, link);

        EmailDocument stored = Through(request, "msg");
        Assert.DoesNotContain(property, string.Join("\n", new EmailDocumentWriter().Write(stored, Stream.Null, EmailFileFormat.Eml).Diagnostics.Select(item => item.Message)), StringComparison.Ordinal);
        Assert.Contains("\r\n" + name + ":" + link + "\r\n", ToCalendar(stored).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
        foreach (string format in new[] { "eml", "ics" }) Assert.Equal(link, Through(Through(stored, format), "msg").Mapi.GetValueOrDefault(key));
    }

    [Theory]
    [InlineData(1, "https://meet.example.com/room-1", true)]
    [InlineData(0, "https://meet.example.com/room-1", false)]
    [InlineData(2, "conf:sip:ann@example.com", false)]
    public void NetShowLinkCountsOnlyForAnOnlineMeeting(int type, string link, bool isKept) {
        EmailDocument request = Request("Agenda");
        request.Mapi.Set(new MapiPropertyKey<int>("PidLidConferencingType", MapiPropertySets.Appointment, 0x8241, MapiPropertyType.Integer32), type);
        request.Mapi.Set(new MapiPropertyKey<string>("PidLidNetShowUrl", MapiPropertySets.Appointment, 0x8248, MapiPropertyType.Unicode), link);

        Assert.Equal(isKept ? "Agenda\n\n" + link : "Agenda", Text(Through(request, "msg").CreateMeetingUpdate().Document));
    }

    [Fact]
    public void ChangedLocationDoesNotTakeTheLinkToJoinAway() {
        const string link = "https://meet.example.com/room-1";
        EmailDocument draft = Invitation("Agenda", "DESCRIPTION:Agenda\nLOCATION:" + link + "\nCONFERENCE;VALUE=URI:" + link + "\n").CreateMeetingUpdate().Document;
        Assert.Equal("Agenda", Text(draft));
        draft.Appointment!.Location = "Room 2";

        foreach (string format in new[] { "eml", "msg", "ics" })
            Assert.Equal("Agenda\n\n" + link, Text(Through(draft, format).CreateMeetingUpdate().Document));
    }

    [Theory]
    [InlineData("javascript:alert(1)", false, false)]
    [InlineData("javascript://example.com/%0aalert(1)", false, false)]
    [InlineData("Room <5>", true, false)]
    [InlineData("tel:+1-412-555-0123", true, true)]
    public void OnlyAnAddressBecomesALinkInTheMarkup(string value, bool isKept, bool isLink) {
        EmailCompositionResult result = Invitation("Agenda", "X-ALT-DESC;FMTTYPE=text/html:<p>Agenda</p>\nCONFERENCE:" + value + "\n", "<p>Agenda</p>").CreateMeetingUpdate();

        string encoded = System.Net.WebUtility.HtmlEncode(value);
        Assert.Equal("<p>Agenda</p>" + (isLink ? "<p><a href=\"" + encoded + "\">" + encoded + "</a></p>" : isKept ? "<p>" + encoded + "</p>" : ""), result.Document.Body.Html!.Trim());
        Assert.Equal(isKept, Text(result.Document).Contains(value));
        Assert.Equal(!isKept, result.Diagnostics.Any(item => item.Message.EndsWith(": CONFERENCE.", StringComparison.Ordinal)));
    }

    [Fact]
    public void TextOfADescriptionWithMarkupHasTheAddressesOfItsLinks() {
        EmailDocument request = Invitation("Thursday 10am", "X-ALT-DESC;FMTTYPE=text/html:<p>Agenda <a href=\"https://example.com/plan?a=1&amp;b=2\">Plan</a></p>\n");

        EmailDocument update = request.CreateMeetingUpdate().Document;

        Assert.Equal("Agenda Plan\nhttps://example.com/plan?a=1&b=2", Text(update));
        Assert.Contains("https://example.com/plan?a=1&b=2", ToCalendar(update).ToIcs().Replace("\r\n ", ""), StringComparison.Ordinal);
    }

    [Fact]
    public void AddressThatOnlyTheMailNamesIsNotInvited() {
        EmailDocument request = Invitation("Agenda", "DESCRIPTION:Agenda\n");
        request.RecipientList.Add(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("eve@example.com")));

        Assert.Empty(request.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.ResponseAccepted).Diagnostics);
        Assert.Equal("EMAIL_COMPOSITION_ATTENDEE_NOT_INVITED", Assert.Single(request.CreateMeetingResponse(new EmailAddress("eve@example.com"),
            OutlookMeetingCommunicationKind.ResponseAccepted).Diagnostics).Code);
    }

    [Fact]
    public void SomebodyWhoOnlyGotTheMailDoesNotBecomeAnAttendee() {
        EmailDocument request = Invitation("Agenda", "DESCRIPTION:Agenda\nATTENDEE;CUTYPE=ROOM:mailto:room@example.com\n");
        request.RecipientList.Add(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("eve@example.com")));
        request.RecipientList.Add(new EmailRecipient(EmailRecipientKind.ReplyTo, new EmailAddress("office@example.com")));

        foreach (EmailCompositionResult result in new[] { request.CreateMeetingUpdate(), request.CreateMeetingCancellation() }) {
            Assert.Equal(new[] { "bob@example.com", "office@example.com", "room@example.com" }, result.Document.Recipients.Select(recipient => recipient.Address.Address).OrderBy(address => address));
            Assert.Equal(new[] { "mailto:bob@example.com", "mailto:room@example.com" },
                Assert.Single(ToCalendar(result.Document).GetComponents("VEVENT")).GetProperties("ATTENDEE").Select(property => property.Value).OrderBy(address => address));
            Assert.Equal("EMAIL_COMPOSITION_RECIPIENT_OMITTED", Assert.Single(result.Diagnostics).Code);
        }
    }

    [Theory]
    [InlineData("https://redirect.example.com/?u=https://meet.example.com/room-1", 2)]
    [InlineData("Join:https://meet.example.com/room-1", 1)]
    public void LinkInsideOfAnotherLinkIsNotTheLink(string text, int count) {
        EmailDocument update = Invitation(text, "DESCRIPTION:" + text + "\nCONFERENCE;VALUE=URI:https://meet.example.com/room-1\n").CreateMeetingUpdate().Document;

        Assert.Equal(count, Count(Text(update), "https://meet.example.com/room-1"));
    }

    [Fact]
    public void PictureOfTheCalendarDescriptionStaysAndThatOfTheMailTextGoes() {
        EmailDocument invitation = Invitation("Thursday 10am", "X-ALT-DESC;FMTTYPE=text/html:<p>Agenda <img src=\"cid:plan@example.com\"></p>\n",
            "<p>Thursday 10am <img src=\"cid:clock@example.com\"></p>", "plan@example.com", "clock@example.com");

        foreach (EmailDocument message in new[] { invitation.CreateMeetingUpdate().Document, invitation.CreateMeetingCancellation().Document })
            Assert.Equal("plan@example.com", Assert.Single(Through(message, "eml").Attachments, attachment => attachment.ContentType == "image/png").ContentId!.Trim('<', '>'));
        Assert.Empty(invitation.CreateMeetingUpdate("New agenda").Document.Attachments);
    }

    private static void AssertHasLinkOnce(EmailDocument message, string link) {
        Assert.Equal(1, Count(message.Body.Text + "\n" + message.Appointment!.Location, link));
        ContentLineComponent item = Assert.Single(ToCalendar(message).GetComponents("VEVENT"));
        Assert.Equal(1, Count(string.Join("\n", new[] { "DESCRIPTION", "LOCATION" }.Select(name => item.GetFirstProperty(name)?.Value)), link));
    }

    private static int Count(string text, string value) => (text.Length - text.Replace(value, "").Length) / value.Length;

    [Theory]
    [InlineData("event@example.com", false)]
    [InlineData("holiday@example.com", true)]
    [InlineData("event@example.com holiday@example.com", true)]
    [InlineData("", true)]
    public void UpdateLeavesOutOnlyTheCalendarOfItsMeeting(string uids, bool isKept) {
        EmailDocument request = Request("Agenda", new OutlookAppointment { Uid = "event@example.com" });
        string calendar = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Example//EN\r\n" + string.Concat(uids.Split(' ').Where(uid => uid.Length > 0).Select(uid =>
            "BEGIN:VEVENT\r\nUID:" + uid + "\r\nDTSTAMP:20270101T080000Z\r\nDTSTART:20270201T090000Z\r\nSUMMARY:Day off\r\nEND:VEVENT\r\n")) + "END:VCALENDAR\r\n";
        request.AddAttachment(new MemoryStream(Encoding.ASCII.GetBytes(calendar)), "schedule.ics");

        foreach (string format in new[] { "eml", "msg" }) {
            EmailDocument update = Through(Through(request, format).CreateMeetingUpdate().Document, format);

            EmailAttachment[] files = update.Attachments.Where(attachment => attachment.FileName == "schedule.ics").ToArray();
            Assert.Equal(isKept ? 1 : 0, files.Length);
            if (isKept) Assert.Equal(calendar, Encoding.ASCII.GetString(files[0].Content!));
            Assert.Equal("event@example.com", update.Appointment!.Uid);
        }
    }

    [Fact]
    public void ComposerRefusesOrReportsWhatCannotWork() {
        EmailDocument request = Request();
        EmailDocument response = request.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.ResponseAccepted).Document;
        Assert.Throws<ArgumentException>(() => EmailDocument.CreateMeetingRequest(Ann, "Planning", new OutlookAppointment()));
        Assert.Throws<InvalidOperationException>(() => new EmailDocument().CreateMeetingUpdate());
        Assert.Throws<InvalidOperationException>(() => response.CreateMeetingUpdate());
        Assert.Throws<InvalidOperationException>(() => request.CreateMeetingCancellation().Document.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.ResponseAccepted));
        Assert.Throws<ArgumentOutOfRangeException>(() => request.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.Cancellation));

        Assert.Equal("EMAIL_COMPOSITION_ATTENDEE_NOT_INVITED", Assert.Single(request.CreateMeetingResponse(new EmailAddress("eve@example.com"),
            OutlookMeetingCommunicationKind.ResponseAccepted).Diagnostics).Code);
        request.From = new EmailAddress("/o=Example/cn=ann", "Ann", "EX");
        EmailCompositionResult unresolved = request.CreateMeetingResponse(Bob, OutlookMeetingCommunicationKind.ResponseAccepted);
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
        EmailDocument request = EmailDocument.CreateMeetingRequest(Ann, "Planning", appointment, text, At(0)).Document;
        request.AddRecipient(EmailRecipientKind.To, Bob);
        return request;
    }

    /// <summary>An invitation the way a service sends it.</summary>
    private static EmailDocument Invitation(string text, string lines, string? html = null, params string[] pictures) => new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes((
        "From: Ann <ann@example.com>\nTo: bob@example.com\nSubject: Planning\nMIME-Version: 1.0\n" + (pictures.Length == 0 ? "" : "Content-Type: multipart/related; boundary=r\n\n--r\n") +
        "Content-Type: multipart/alternative; boundary=a\n\n--a\nContent-Type: text/plain\n\n" + text + (html == null ? "" : "\n--a\nContent-Type: text/html\n\n" + html) + "\n--a\nContent-Type: text/calendar; method=REQUEST; charset=utf-8\n\n" +
        "BEGIN:VCALENDAR\nPRODID:-//Example//EN\nVERSION:2.0\nMETHOD:REQUEST\nBEGIN:VEVENT\nUID:event@example.com\nDTSTAMP:20270101T080000Z\nDTSTART:20270107T090000Z\nDTEND:20270107T100000Z\n" +
        "SUMMARY:Planning\n" + lines + "ORGANIZER;CN=Ann:mailto:ann@example.com\nATTENDEE;RSVP=TRUE;CN=Bob:mailto:bob@example.com\nEND:VEVENT\nEND:VCALENDAR\n--a--\n" +
        string.Concat(pictures.Select(id => "--r\nContent-Type: image/png\nContent-ID: <" + id + ">\nContent-Disposition: inline\nContent-Transfer-Encoding: base64\n\niVBORw0KGgo=\n")) +
        (pictures.Length == 0 ? "" : "--r--\n")).Replace("\n", "\r\n"))).Document;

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
