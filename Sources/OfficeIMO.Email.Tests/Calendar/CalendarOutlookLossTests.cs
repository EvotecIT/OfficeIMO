using System.Globalization;

namespace OfficeIMO.Email.Tests;

/// <summary>
/// Saves mail with a calendar as MSG under the default loss policy. Every value is still there afterwards, or a diagnostic names it.
/// </summary>
public sealed class CalendarOutlookLossTests {
    private const string Owner = "From: Owner <owner@example.com>\n";
    private const string Relay = "From: Relay <relay@example.com>\n";
    private const string ToAlice = "To: Alice <alice@example.com>\n";
    private const string Organizer = "ORGANIZER;CN=Owner:mailto:owner@example.com\n";
    private const string Alice = "ATTENDEE;CN=Alice;ROLE=REQ-PARTICIPANT;RSVP=TRUE:mailto:alice@example.com\n";
    private const string Answer = "ATTENDEE;CN=Alice;PARTSTAT=ACCEPTED:mailto:alice@example.com\n";
    private const string Reply = "From: Alice <alice@example.com>\nTo: Owner <owner@example.com>\n";
    private const string NotSender = " ?EMAIL_CALENDAR_ORGANIZER_IS_NOT_SENDER";
    private const string FromMessage = " ?EMAIL_CALENDAR_TEXT_FROM_MESSAGE";
    private const string EndFollowsClock = " ?EMAIL_CALENDAR_SERIES_END_FOLLOWS_CLOCK";
    // The second occurrence of a daily series is two hours later. What follows is about that occurrence.
    private const string ThenChange = "RRULE:FREQ=DAILY;COUNT=3\nEND:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nDTSTAMP:20260715T080000Z\n" +
        "RECURRENCE-ID:20260802T100000Z\nDTSTART:20260802T120000Z\nDTEND:20260802T130000Z\n";
    private const string Alarm = "BEGIN:VALARM\nACTION:DISPLAY\nDESCRIPTION:Reminder\nTRIGGER;VALUE=DATE-TIME:20260802T113000Z\nEND:VALARM\n";
    private const string Zone = "BEGIN:VTIMEZONE\nTZID:Zone\n" +
        "BEGIN:DAYLIGHT\nDTSTART:20200329T020000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0200\nRRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU\nEND:DAYLIGHT\n" +
        "BEGIN:STANDARD\nDTSTART:20201025T030000\nTZOFFSETFROM:+0200\nTZOFFSETTO:+0100\nRRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU\nEND:STANDARD\n" +
        "END:VTIMEZONE\n";
    // The same clock changes, for the last time in 2039.
    private const string LateEndingZone = "BEGIN:VTIMEZONE\nTZID:Zone\n" +
        "BEGIN:DAYLIGHT\nDTSTART:20200329T020000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0200\nRRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU;UNTIL=20391231T000000Z\nEND:DAYLIGHT\n" +
        "BEGIN:STANDARD\nDTSTART:20201025T030000\nTZOFFSETFROM:+0200\nTZOFFSETTO:+0100\nRRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU;COUNT=20\nEND:STANDARD\n" +
        "END:VTIMEZONE\n";
    // Outlook has no rule for a single change within a year.
    private const string LateChangingZone = "BEGIN:VTIMEZONE\nTZID:Zone\n" +
        "BEGIN:STANDARD\nDTSTART:20200101T000000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0100\nEND:STANDARD\n" +
        "BEGIN:STANDARD\nDTSTART:20400601T000000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0200\nEND:STANDARD\n" +
        "END:VTIMEZONE\n";
    // Two days with another offset, between two samples of a scan by weeks.
    private const string TwoDayZone = "BEGIN:VTIMEZONE\nTZID:Zone\n" +
        "BEGIN:STANDARD\nDTSTART:20200101T000000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0100\nRDATE:20270105T000000\nEND:STANDARD\n" +
        "BEGIN:DAYLIGHT\nDTSTART:20270103T000000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0200\nEND:DAYLIGHT\n" +
        "END:VTIMEZONE\n";
    // Both rules end in 2027, so the clocks no longer change in 2028.
    private const string EndingZone = "BEGIN:VTIMEZONE\nTZID:Zone\n" +
        "BEGIN:DAYLIGHT\nDTSTART:20260329T020000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0200\nRRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU;UNTIL=20271031T010000Z\nEND:DAYLIGHT\n" +
        "BEGIN:STANDARD\nDTSTART:20261025T030000\nTZOFFSETFROM:+0200\nTZOFFSETTO:+0100\nRRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU;UNTIL=20271031T010000Z\nEND:STANDARD\n" +
        "END:VTIMEZONE\n";
    // Four changes a year are more than an Outlook zone can hold.
    private const string RestlessZone = "BEGIN:VTIMEZONE\nTZID:Zone\n" +
        "BEGIN:DAYLIGHT\nDTSTART:20200329T020000\nTZOFFSETFROM:+0000\nTZOFFSETTO:+0100\nRRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU\nEND:DAYLIGHT\n" +
        "BEGIN:STANDARD\nDTSTART:20200426T030000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0000\nRRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=-1SU\nEND:STANDARD\n" +
        "BEGIN:DAYLIGHT\nDTSTART:20200531T020000\nTZOFFSETFROM:+0000\nTZOFFSETTO:+0100\nRRULE:FREQ=YEARLY;BYMONTH=5;BYDAY=-1SU\nEND:DAYLIGHT\n" +
        "BEGIN:STANDARD\nDTSTART:20201025T030000\nTZOFFSETFROM:+0100\nTZOFFSETTO:+0000\nRRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU\nEND:STANDARD\n" +
        "END:VTIMEZONE\n";

    /// <summary>
    /// The expectation is "lost NAME" when saving is refused with that name. Otherwise it lists lines the calendar made from the
    /// MSG has (=LINE), properties it does not have (!NAME) and diagnostics that say what differs (?CODE).
    /// </summary>
    [Theory]
    // Sender and organizer.
    [InlineData("REQUEST", Relay + ToAlice, Organizer + Alice, "=ORGANIZER;CN=Owner:mailto:owner@example.com" + NotSender)]
    [InlineData("REQUEST", Relay + "Sender: Sec <sec@example.com>\n" + ToAlice, Organizer + Alice, "=ORGANIZER;CN=Owner:mailto:owner@example.com" + NotSender)]
    [InlineData("REQUEST", "From: Owner via List <owner@example.com>\n" + ToAlice, Organizer + Alice, "=ORGANIZER;CN=Owner:mailto:owner@example.com")]
    [InlineData("REQUEST", "From: Sec <sec@example.com>\n" + ToAlice, "ORGANIZER;SENT-BY=\"mailto:sec@example.com\":mailto:owner@example.com\n" + Alice,
        "=ORGANIZER;SENT-BY=mailto:sec@example.com:mailto:owner@example.com" + NotSender)]
    [InlineData("REQUEST", Owner + ToAlice, "ORGANIZER;CN=Owner;SENT-BY=\"mailto:sec@example.com\":mailto:owner@example.com\n" + Alice,
        "=ORGANIZER;CN=Owner;SENT-BY=mailto:sec@example.com:mailto:owner@example.com")]
    [InlineData("REQUEST", Relay + ToAlice, "ORGANIZER;SENT-BY=\"mailto:sec@example.com\":mailto:owner@example.com\n" + Alice, "lost ORGANIZER;SENT-BY")]
    [InlineData("REQUEST", Owner + ToAlice, Alice, "lost a meeting without ORGANIZER")]
    [InlineData("PUBLISH", Owner, "", "!ORGANIZER")]
    [InlineData("PUBLISH", Owner, Organizer, "=ORGANIZER;CN=Owner:mailto:owner@example.com")]
    // Recipients and attendees.
    [InlineData("REQUEST", Owner + ToAlice, Organizer, "lost a recipient who is not an ATTENDEE")]
    [InlineData("REQUEST", Owner + ToAlice + "Cc: Bob <bob@example.com>\n", Organizer + Alice, "lost a recipient who is not an ATTENDEE")]
    [InlineData("REQUEST", Owner + "Bcc: Alice <alice@example.com>\n", Organizer + Alice, "lost ATTENDEE")]
    [InlineData(null, Owner + "To: Bob <bob@example.com>\n", Organizer + Alice, "lost a recipient who is not an ATTENDEE")]
    [InlineData(null, Owner + ToAlice, "", "!ATTENDEE")]
    // Attendee parameters.
    [InlineData("REQUEST", Owner + ToAlice, Organizer + Alice + "ATTENDEE;CUTYPE=ROOM:mailto:room@example.com\n",
        "=ATTENDEE;CUTYPE=ROOM;ROLE=NON-PARTICIPANT:mailto:room@example.com")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + Alice + "ATTENDEE;CUTYPE=RESOURCE:mailto:beamer@example.com\n",
        "=ATTENDEE;CUTYPE=RESOURCE;ROLE=NON-PARTICIPANT:mailto:beamer@example.com")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + Alice + "ATTENDEE;CUTYPE=ROOM;ROLE=OPT-PARTICIPANT:mailto:room@example.com\n", "lost ATTENDEE;ROLE=OPT-PARTICIPANT")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + "ATTENDEE;RSVP=FALSE:mailto:alice@example.com\n", "=ATTENDEE;CN=Alice;ROLE=REQ-PARTICIPANT:mailto:alice@example.com")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + Alice + "ATTENDEE;CN=Bob:mailto:bob@example.com\n",
        "=ATTENDEE;CN=Alice;ROLE=REQ-PARTICIPANT;RSVP=TRUE:mailto:alice@example.com =ATTENDEE;CN=Bob;ROLE=REQ-PARTICIPANT:mailto:bob@example.com")]
    [InlineData("PUBLISH", Owner + ToAlice, Organizer + "ATTENDEE;PARTSTAT=TENTATIVE;RSVP=TRUE:mailto:alice@example.com\n",
        "=ATTENDEE;CN=Alice;PARTSTAT=TENTATIVE;ROLE=REQ-PARTICIPANT;RSVP=TRUE:mailto:alice@example.com")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + "ATTENDEE;DELEGATED-TO=\"mailto:bob@example.com\":mailto:alice@example.com\n", "lost ATTENDEE;DELEGATED-TO")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + "ATTENDEE;DELEGATED-FROM=\"mailto:bob@example.com\":mailto:alice@example.com\n", "lost ATTENDEE;DELEGATED-FROM")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + "ATTENDEE;SENT-BY=\"mailto:bob@example.com\":mailto:alice@example.com\n", "lost ATTENDEE;SENT-BY")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + "ATTENDEE;CUTYPE=GROUP:mailto:alice@example.com\n", "lost ATTENDEE;CUTYPE=GROUP")]
    [InlineData("REQUEST", Owner + ToAlice, Organizer + "ATTENDEE;X-NUM-GUESTS=2:mailto:alice@example.com\n", "lost ATTENDEE;X-NUM-GUESTS")]
    // Responses.
    [InlineData("REPLY", Reply, Organizer + Answer, "=ORGANIZER;CN=Owner:mailto:owner@example.com =ATTENDEE;CN=Alice;PARTSTAT=ACCEPTED:mailto:alice@example.com")]
    [InlineData("REPLY", "From: Alice <alice@example.com>\nTo: Bob <bob@example.com>, Owner <owner@example.com>\n", Organizer + Answer,
        "=ORGANIZER;CN=Owner:mailto:owner@example.com")]
    [InlineData("REPLY", "From: Bob <bob@example.com>\nSender: Alice <alice@example.com>\nTo: Owner <owner@example.com>\n", Organizer + Answer, "lost ATTENDEE")]
    [InlineData("REPLY", Reply, Organizer + Answer + "ATTENDEE;PARTSTAT=DECLINED:mailto:bob@example.com\n", "lost ATTENDEE")]
    [InlineData("REPLY", Reply, Organizer + "ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:alice@example.com\n", "lost ATTENDEE;PARTSTAT=NEEDS-ACTION")]
    [InlineData("REPLY", Reply, Organizer, "lost a response without ATTENDEE")]
    [InlineData("REPLY", Reply, "ORGANIZER;SENT-BY=\"mailto:sec@example.com\":mailto:owner@example.com\n" + Answer, "lost ORGANIZER;SENT-BY")]
    // Texts and identifiers.
    [InlineData("REQUEST", Owner + ToAlice + "Message-ID: <mail@example.com>\n", Organizer + Alice, "=UID:event@example.com")]
    [InlineData("REQUEST", Owner + ToAlice + "Subject: Budget\n", Organizer + Alice, "=SUMMARY:Budget" + FromMessage)]
    [InlineData("REQUEST", Owner + ToAlice + "Subject: Budget\n", "SUMMARY:Planning\n" + Organizer + Alice, "lost SUMMARY")]
    [InlineData("PUBLISH", Owner, "BODY:Agenda\n", "=DESCRIPTION:Agenda" + FromMessage)]
    [InlineData("PUBLISH", Owner, "BODY:Agenda and more\nDESCRIPTION:Agenda\n", "=DESCRIPTION:Agenda~and~more" + FromMessage)]
    [InlineData("PUBLISH", Owner, "BODY:Agenda and more\nDESCRIPTION:<b>Agenda</b><br>and more\n", "=DESCRIPTION:Agenda~and~more" + FromMessage)]
    [InlineData("PUBLISH", Owner, "BODY:Hello\nDESCRIPTION:Agenda\n", "lost DESCRIPTION")]
    // Links and markup in a description, and links to an online meeting.
    [InlineData("PUBLISH", Owner, "BODY:Agenda here\nDESCRIPTION:Agenda <a href=\"https://example.com/a?b=1&amp;c=2\">here</a>\n", "lost DESCRIPTION")]
    [InlineData("PUBLISH", Owner, "BODY:Agenda here https://example.com/a?b=1&c=2.\nDESCRIPTION:Agenda <a href=\"https://example.com/a?b=1&amp;c=2\">here</a>\n",
        "=DESCRIPTION:Agenda~here~https://example.com/a?b=1&c=2." + FromMessage)]
    [InlineData("PUBLISH", Owner, "BODY:Agenda here https://example.com/ab\nDESCRIPTION:Agenda <a href=https://example.com/a>here</a>\n", "lost DESCRIPTION")]
    [InlineData("PUBLISH", Owner, "BODY:Write to ann@example.com\nDESCRIPTION:Write to <a href=\"mailto:ann@example.com\">ann@example.com</a>\n", "=DESCRIPTION:Write~to~ann@example.com" + FromMessage)]
    [InlineData("PUBLISH", Owner, "BODY:Budget\nDESCRIPTION:Budget <draft missing>\n", "lost DESCRIPTION")]
    [InlineData("PUBLISH", Owner, "BODY:Budget\nDESCRIPTION:<b>Budget</b> < 5\n", "lost DESCRIPTION")]
    [InlineData("PUBLISH", Owner, "BODY:Agenda\nDESCRIPTION:Agenda\nX-ALT-DESC;FMTTYPE=text/html:<a href=\"https&#58\\;//example.com/\">Agenda</a>\n", "lost X-ALT-DESC")]
    [InlineData("PUBLISH", Owner, "X-GOOGLE-CONFERENCE:https://example.com/meet\n", "lost X-GOOGLE-CONFERENCE")]
    [InlineData("PUBLISH", Owner, "BODY:Join https://example.com/meet\nCONFERENCE;VALUE=URI:https://example.com/meet\n", "=DESCRIPTION:Join~https://example.com/meet" + FromMessage)]
    [InlineData("PUBLISH", Owner, "BODY:Join us\nDESCRIPTION:Join us: https://example.com/meet\nURL:https://example.com/meet\n", "lost URL")]
    [InlineData("PUBLISH", Owner, "X-MICROSOFT-ONLINEMEETINGCONFLINK:conf:sip:ann@example.com\\;gruu\nX-MICROSOFT-SKYPETEAMSMEETINGURL:\n", "lost X-MICROSOFT-ONLINEMEETINGCONFLINK")]
    [InlineData("PUBLISH", Owner, "X-MICROSOFT-ONLINEMEETINGINFORMATION:{\"JoinUrl\":\"https://example.com/meet\"}\n", "lost X-MICROSOFT-ONLINEMEETINGINFORMATION")]
    [InlineData("PUBLISH", Owner, "X-MICROSOFT-ONLINEMEETINGINFORMATION:{\"JoinUrl\":\"https:\\/\\/example.com\\/meet\"}\n", "lost X-MICROSOFT-ONLINEMEETINGINFORMATION")]
    [InlineData("PUBLISH", Owner, "X-MICROSOFT-ONLINEMEETINGINFORMATION:{\"JoinUrl\":\"https:\\\\/\\\\/example.com\\\\/meet\"}\n", "lost X-MICROSOFT-ONLINEMEETINGINFORMATION")]
    [InlineData("PUBLISH", Owner, "BODY:Join https://example.com/meet?a=1&b=2\nX-MICROSOFT-ONLINEMEETINGINFORMATION:{\"JoinUrl\":\"https:\\/\\/example.com\\/meet?a=1\\u0026b=2\"}\n", "=DESCRIPTION:Join~https://example.com/meet?a=1&b=2" + FromMessage)]
    [InlineData("PUBLISH", Owner, "X-MICROSOFT-ONLINEMEETINGINFORMATION:Call 1234\n", "lost X-MICROSOFT-ONLINEMEETINGINFORMATION")]
    [InlineData("PUBLISH", Owner, "BODY:Join https://example.com/join?id=0\nURL:https://example.com/join?id=0/\n", "lost URL")]
    [InlineData("PUBLISH", Owner, "BODY:Join https://example.com/join/\nURL:https://example.com/join\n", "lost URL")]
    [InlineData("PUBLISH", Owner, "BODY:See https://example.com.\nURL:https://example.com/\n", "=DESCRIPTION:See~https://example.com." + FromMessage)]
    [InlineData("PUBLISH", Owner, "X-MICROSOFT-ONLINEMEETINGINFORMATION:{\"OnlineMeetingChannelId\":null\\,\"OnlineMeetingProvider\":3}\nX-MICROSOFT-ONLINEMEETINGCONFLINK:\n", "")]
    [InlineData("PUBLISH", Owner, "LOCATION:Office\nX-APPLE-STRUCTURED-LOCATION;VALUE=URI;X-TITLE=Office:geo:52.2,21.0\n", "=LOCATION:Office ?EMAIL_CALENDAR_PLACE_COORDINATES_OMITTED")]
    [InlineData("PUBLISH", Owner, "X-APPLE-STRUCTURED-LOCATION;VALUE=URI;X-TITLE=Office:geo:52.2,21.0\n", "lost X-APPLE-STRUCTURED-LOCATION")]
    // State.
    [InlineData("REQUEST", Owner + ToAlice, Organizer + Alice + "STATUS:TENTATIVE\n", "=STATUS:TENTATIVE")]
    [InlineData("PUBLISH", Owner + ToAlice, "STATUS:CANCELLED\n", "=STATUS:CANCELLED !ORGANIZER !ATTENDEE")]
    [InlineData("PUBLISH", Owner, "STATUS:X-UNSURE\n", "lost STATUS")]
    [InlineData("PUBLISH", Owner, "PRIORITY:9\n", "=PRIORITY:9")]
    [InlineData("PUBLISH", Owner, "PRIORITY:3\n", "lost PRIORITY")]
    [InlineData("PUBLISH", Owner + "Date: Fri, 17 Jul 2026 09:00:05 +0000\n", "CREATED:20260710T080000Z\n", "=DTSTAMP:20260715T080000Z created")]
    [InlineData("PUBLISH", Owner + "Date: Fri, 17 Jul 2026 09:00:05 +0000\n", "CREATED:20260710T080000Z\nLAST-MODIFIED:20260716T080000Z\n", "=DTSTAMP:20260716T080000Z created")]
    // Time zones: an occurrence and an exception before the first rule, a rule that ends, and one Outlook has no room for.
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=WEEKLY;COUNT=3\nEXDATE;TZID=Zone:20240108T090000\n", "", EndingZone, "DTSTART;TZID=Zone:20240101T090000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=MONTHLY;COUNT=30\n", "", EndingZone, "DTSTART;TZID=Zone:20260601T090000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=MONTHLY;COUNT=30\n", "lost VTIMEZONE", RestlessZone, "DTSTART;TZID=Zone:20260601T090000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=MONTHLY\n", "", LateEndingZone, "DTSTART;TZID=Zone:20260601T090000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=MONTHLY\n", "lost VTIMEZONE", LateChangingZone, "DTSTART;TZID=Zone:20260601T090000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=20\n", "", TwoDayZone, "DTSTART;TZID=Zone:20261225T090000\n")]
    // Lengths across a clock change: days follow the clock, hours and DTEND are exact, and Outlook follows the clock.
    [InlineData("PUBLISH", Owner, "", "=DTEND;TZID=Zone:20260329T130000", Zone, "DTSTART;TZID=Zone:20260328T120000\nDURATION:P1DT1H\n")]
    [InlineData("PUBLISH", Owner, "", "=DTEND;TZID=Zone:20260329T130000", Zone, "DTSTART;TZID=Zone:20260328T120000\nDURATION:PT24H\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=4\n", "=DURATION:P1D", Zone, "DTSTART;TZID=Zone:20260327T120000\nDURATION:P1D\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=4\n", EndFollowsClock, Zone, "DTSTART;TZID=Zone:20260327T120000\nDURATION:PT24H\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=4\n", "=DTEND;TZID=Zone:20260327T070000 =DTEND;TZID=Zone:20260329T070000" + EndFollowsClock, Zone, "DTSTART;TZID=Zone:20260326T230000\nDTEND;TZID=Zone:20260327T070000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=4\n", "=DTEND;TZID=Zone:20260427T070000", Zone, "DTSTART;TZID=Zone:20260426T230000\nDTEND;TZID=Zone:20260427T070000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=WEEKLY;COUNT=3\n", "", Zone, "DTSTART;TZID=Zone:20260329T013000\nDTEND;TZID=Zone:20260329T033000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=WEEKLY;COUNT=3\n", "=DURATION:PT7H =DTEND;TZID=Zone:20260329T060000" + EndFollowsClock, Zone, "DTSTART;TZID=Zone:20260328T230000\nDTEND;TZID=Zone:20260329T070000\n")]
    // Changed occurrences.
    [InlineData("PUBLISH", Owner, ThenChange + Alarm, "=TRIGGER:-PT30M")]
    [InlineData("PUBLISH", Owner, ThenChange + "BEGIN:VALARM\nACTION:DISPLAY\nTRIGGER;VALUE=DATE-TIME:20260802T113020Z\nEND:VALARM\n", "lost TRIGGER of a changed occurrence")]
    [InlineData("PUBLISH", Owner, ThenChange + Alarm + Alarm, "lost another VALARM of a changed occurrence")]
    [InlineData("PUBLISH", Owner, ThenChange + "BEGIN:VALARM\nACTION:EMAIL\nTRIGGER:-PT5M\nEND:VALARM\n", "lost VALARM;ACTION=EMAIL of a changed occurrence")]
    [InlineData("PUBLISH", Owner, Organizer + Alice + ThenChange + Organizer + Alice, "=ATTENDEE;CN=Alice;ROLE=REQ-PARTICIPANT;RSVP=TRUE:mailto:alice@example.com")]
    [InlineData("PUBLISH", Owner, Organizer + Alice + ThenChange + Organizer + "ATTENDEE;CN=Alice;RSVP=TRUE;PARTSTAT=DECLINED:mailto:alice@example.com\n", "lost ATTENDEE;PARTSTAT=DECLINED of a changed occurrence")]
    [InlineData("PUBLISH", Owner, Organizer + Alice + "ATTENDEE:mailto:bob@example.com\n" + ThenChange + Organizer + Alice, "lost ATTENDEE of a changed occurrence")]
    [InlineData("PUBLISH", Owner, "SUMMARY:Planning\n" + ThenChange + "SUMMARY:\n", "=SUMMARY:Planning =SUMMARY:")]
    [InlineData("PUBLISH", Owner, "STATUS:TENTATIVE\n" + ThenChange + "STATUS:CONFIRMED\n", "=X-MICROSOFT-CDO-BUSYSTATUS:TENTATIVE =X-MICROSOFT-CDO-BUSYSTATUS:BUSY")]
    [InlineData("PUBLISH", Owner, ThenChange + "STATUS:TENTATIVE\nTRANSP:TRANSPARENT\n", "lost STATUS of a changed occurrence")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=3\nEND:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nRECURRENCE-ID;TZID=Zone:20261025T090000\nDTSTART:20261025T013000Z\nDTEND:20261025T030000Z\n",
        "lost a changed occurrence in an hour the clock repeats", Zone, "DTSTART;TZID=Zone:20261024T090000\nDTEND;TZID=Zone:20261024T100000\n")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=3\nEND:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nRECURRENCE-ID:20260802T100000Z\nDTSTART:20260802T120000Z\n", "")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=9;INTERVAL=3\nEND:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nRECURRENCE-ID;VALUE=DATE:20260804\nDTSTART;VALUE=DATE:20260805\n", "",
        "", "DTSTART;VALUE=DATE:20260801\nDTEND;VALUE=DATE:20260803\n")]
    [InlineData("PUBLISH", Owner, "ORGANIZER;SENT-BY=\"mailto:sec@example.com\":mailto:owner@example.com\n" + Alice + ThenChange +
        "ORGANIZER;SENT-BY=\"mailto:other@example.com\":mailto:owner@example.com\n" + Alice, "lost ORGANIZER;SENT-BY of a changed occurrence")]
    // Only the last version of a change counts.
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=3\n" + "END:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nSEQUENCE:2\nRECURRENCE-ID:20260802T100000Z\nDTSTART:20260802T120000Z\nDTEND:20260802T130000Z\n" +
        "END:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nSEQUENCE:1\nRECURRENCE-ID;RANGE=THISANDFUTURE:20260802T100000Z\nDTSTART:20260802T140000\nBEGIN:X-NOTE\nEND:X-NOTE\n", "=DTSTART:20260802T120000Z")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=3\n" + "END:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nSEQUENCE:1\nRECURRENCE-ID:20260802T100000Z\nDTSTART:20260802T120000Z\n" +
        "END:VEVENT\nBEGIN:VEVENT\nUID:event@example.com\nSEQUENCE:2\nRECURRENCE-ID:20260802T100000Z\nDTSTART:20260802T140000\n", "lost a time without a time zone")]
    [InlineData("PUBLISH", Owner, "EXDATE:20260801T100000Z\n", "lost EXDATE")]
    [InlineData("PUBLISH", Owner, "RECURRENCE-ID:20260801T100000Z\n", "=RECURRENCE-ID:20260801T100000Z")]
    [InlineData("PUBLISH", Owner, "RECURRENCE-ID;RANGE=THISANDFUTURE:20260801T100000Z\n", "lost RECURRENCE-ID;RANGE=THISANDFUTURE")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=WEEKLY;BYDAY=MO;COUNT=1\nEXDATE:20260801T100000Z\n", "lost RRULE")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=WEEKLY;BYDAY=MO;COUNT=1\n", "!RRULE")]
    // Reminders: a day before follows the clock, Outlook counts minutes, and a series has one number of them.
    [InlineData("PUBLISH", Owner, "BEGIN:VALARM\nACTION:DISPLAY\nTRIGGER:-P1D\nEND:VALARM\n", "=TRIGGER:-PT23H", Zone, "DTSTART;TZID=Zone:20260329T120000\nDTEND;TZID=Zone:20260329T130000\n")]
    [InlineData("PUBLISH", Owner, "BEGIN:VALARM\nACTION:DISPLAY\nTRIGGER;RELATED=END:-PT15M\nEND:VALARM\n", "=TRIGGER:PT45M")]
    [InlineData("PUBLISH", Owner, "RRULE:FREQ=DAILY;COUNT=4\nBEGIN:VALARM\nACTION:DISPLAY\nTRIGGER:-P1D\nEND:VALARM\n",
        "=TRIGGER:-PT24H ?EMAIL_CALENDAR_REMINDER_IGNORES_CLOCK_CHANGE", Zone, "DTSTART;TZID=Zone:20260327T120000\nDTEND;TZID=Zone:20260327T130000\n")]
    [InlineData("PUBLISH", Owner, "BEGIN:VALARM\nACTION:AUDIO\nTRIGGER:-PT15M\nEND:VALARM\n", "=ACTION:AUDIO =TRIGGER:-PT15M")]
    [InlineData("PUBLISH", Owner, ThenChange + "BEGIN:VALARM\nACTION:AUDIO\nTRIGGER:-PT15M\nEND:VALARM\n", "lost VALARM;ACTION=AUDIO of a changed occurrence")]
    // The text as HTML.
    [InlineData("PUBLISH", Owner, "DESCRIPTION:Agenda\nX-ALT-DESC;FMTTYPE=text/html:<p>More</p>\n", "=DESCRIPTION:Agenda")]
    [InlineData("PUBLISH", Owner, "BODY:Agenda\nDESCRIPTION:Agenda\nX-ALT-DESC;FMTTYPE=text/html:<p>Agenda</p>\n", "=DESCRIPTION:Agenda")]
    [InlineData("PUBLISH", Owner, "BODY:Agenda\nDESCRIPTION:Agenda\nX-ALT-DESC;FMTTYPE=text/html:<p>More</p>\n", "lost X-ALT-DESC")]
    [InlineData("REPLY", "From: Alice <alice@example.com>\nReply-To: Owner <owner@example.com>\n", Organizer + Answer, "=ORGANIZER;CN=Owner:mailto:owner@example.com")]
    // A task that is only mailed belongs to nobody else. One that repeats has its times in UTC.
    [InlineData(null, Owner + ToAlice, "DUE:20260801T100000Z\n", "=DUE:20260801T100000Z !ATTENDEE", "", "")]
    [InlineData(null, "", "DTSTART:20261006T090000Z\nDUE:20261006T100000Z\nRRULE:FREQ=WEEKLY;COUNT=3\n", "=DTSTART:20261006T090000Z =DUE:20261006T100000Z", "", "")]
    [InlineData(null, "", "DTSTART;VALUE=DATE:20261006\nRRULE:FREQ=WEEKLY;COUNT=3\n", "=DTSTART;VALUE=DATE:20261006 !DUE", "", "")]
    [InlineData(null, "", "DTSTART;VALUE=DATE:20260809\nRRULE:FREQ=YEARLY\nEND:VTODO\nBEGIN:VTODO\nUID:event@example.com\nDTSTAMP:20260715T080000Z\nRECURRENCE-ID;VALUE=DATE:20290809\nSTATUS:CANCELLED\n",
        "lost RECURRENCE-ID", "", "")]
    [InlineData(null, "", "DTSTART;VALUE=DATE:20261006\nDUE;VALUE=DATE:20261007\nRRULE:FREQ=WEEKLY;COUNT=3\nEND:VTODO\nBEGIN:VTODO\nUID:event@example.com\nDTSTAMP:20260715T080000Z\nRECURRENCE-ID;VALUE=DATE:20261013\nDTSTART;VALUE=DATE:20261013\n",
        "lost DUE of a changed occurrence", "", "")]
    [InlineData(null, "", "DTSTART;VALUE=DATE:20261006\nRRULE:FREQ=WEEKLY;COUNT=3\nEND:VTODO\nBEGIN:VTODO\nUID:event@example.com\nDTSTAMP:20260715T080000Z\nRECURRENCE-ID;VALUE=DATE:20261013\nDTSTART;VALUE=DATE:20261013\nDUE;VALUE=DATE:20261014\n",
        "lost DUE of a changed occurrence", "", "")]
    [InlineData(null, "", "DTSTART;VALUE=DATE:20261006\nDUE;VALUE=DATE:20261007\nRRULE:FREQ=WEEKLY;COUNT=3\n" +
        "END:VTODO\nBEGIN:VTODO\nUID:event@example.com\nSEQUENCE:1\nRECURRENCE-ID;VALUE=DATE:20261013\nDTSTART;VALUE=DATE:20261013\n" +
        "END:VTODO\nBEGIN:VTODO\nUID:event@example.com\nSEQUENCE:2\nRECURRENCE-ID;VALUE=DATE:20261013\nDTSTART;VALUE=DATE:20261013\nDUE;VALUE=DATE:20261014\n",
        "=DUE;VALUE=DATE:20261007", "", "")]
    [InlineData(null, "", "DTSTART;TZID=Zone:20261006T090000\nRRULE:FREQ=WEEKLY;COUNT=9\n", "lost the time zone of a recurring task", Zone, "")]
    [InlineData(null, "", "DTSTART;TZID=Zone:20260328T120000\nDUE;TZID=Zone:20260329T160000\nRRULE:FREQ=DAILY;COUNT=1\n", "=DUE:20260329T140000Z", Zone, "")]
    // Tasks keep dates.
    [InlineData(null, "", "DUE;VALUE=DATE:20260801\n", "=DUE;VALUE=DATE:20260801", "", "")]
    [InlineData(null, "", "DTSTART;VALUE=DATE:20260730\nDUE;VALUE=DATE:20260801\n", "=DTSTART;VALUE=DATE:20260730 =DUE;VALUE=DATE:20260801", "", "")]
    [InlineData(null, "", "DUE:20260801T000000Z\n", "=DUE;VALUE=DATE:20260801 ?EMAIL_CALENDAR_TASK_TIME_BECOMES_DATE", "", "")]
    [InlineData(null, "", "DUE:20260801T100000Z\n", "=DUE:20260801T100000Z", "", "")]
    [InlineData(null, "", "DTSTART:20260730T080000Z\nDUE;VALUE=DATE:20260801\n", "lost DUE;VALUE=DATE", "", "")]
    // The end of a period is longer than the whole days of the event.
    [InlineData("PUBLISH", Owner, "X-MICROSOFT-CDO-ALLDAYEVENT:TRUE\nRDATE;VALUE=PERIOD:20261224T000000Z/20261226T000000Z\n", "lost RDATE", "", "DTSTART:20261224T000000Z\nDTEND:20261225T000000Z\n")]
    [InlineData("PUBLISH", Owner, "X-MICROSOFT-CDO-ALLDAYEVENT:TRUE\nRDATE;VALUE=PERIOD:20261224T000000Z/20261225T120000Z\n", "lost RDATE", "", "DTSTART:20261224T000000Z\nDTEND:20261225T000000Z\n")]
    public void CalendarValueIsKeptInMsgOrNamed(string? method, string headers, string lines, string expected, string zone = "",
        string start = "DTSTART:20260801T100000Z\nDTEND:20260801T110000Z\n") {
        string component = start.Length == 0 ? "VTODO" : "VEVENT";
        string? body = lines.StartsWith("BODY:", StringComparison.Ordinal) ? lines.Substring(5, lines.IndexOf('\n') - 5) : null;
        if (body != null) lines = lines.Substring(lines.IndexOf('\n') + 1);
        string calendar = ("BEGIN:VCALENDAR\nPRODID:-//Example//Calendar//EN\nVERSION:2.0\n" + (method == null ? "" : "METHOD:" + method + "\n") + zone +
            "BEGIN:" + component + "\nUID:event@example.com\nDTSTAMP:20260715T080000Z\n" + start + lines + "END:" + component + "\nEND:VCALENDAR\n")
            .Replace("\n", "\r\n");
        string part = "Content-Type: text/calendar; charset=utf-8\r\n\r\n" + calendar;
        if (body != null) part = "Content-Type: multipart/alternative; boundary=x\r\n\r\n--x\r\nContent-Type: text/plain\r\n\r\n" + body + "\r\n--x\r\n" + part + "--x--\r\n";
        EmailDocument source = new EmailDocumentReader().ReadDocument(
            Encoding.ASCII.GetBytes(headers.Replace("\n", "\r\n") + "MIME-Version: 1.0\r\n" + part)).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(source, EmailFileFormat.OutlookMsg);

        if (expected.StartsWith("lost ", StringComparison.Ordinal)) {
            Assert.False(report.CanWrite);
            string message = Assert.Single(report.Diagnostics, value => value.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE").Message;
            Assert.Contains(expected.Substring(5), message.Substring(message.LastIndexOf(": ", StringComparison.Ordinal) + 2).TrimEnd('.')
                .Split(new[] { ", " }, StringSplitOptions.None));
            return;
        }
        Assert.True(report.CanWrite, string.Join("; ", report.Diagnostics.Select(value => value.Message)));
        EmailDocument stored = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg)).Document;
        IcsDocument exported = EmailPortableContentExport.ToCalendar(stored).Document;
        string[] written = exported.GetComponents(component).SelectMany(value => value.Properties.Concat(value.GetComponents("VALARM").SelectMany(alarm => alarm.Properties)))
            .Select(Format).ToArray();

        string[] expectations = expected.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Select(value => value.Replace('~', ' ')).ToArray();
        Assert.Equal(expectations.Where(value => value[0] == '?').Select(value => value.Substring(1)), report.Diagnostics
            .Where(value => value.Code.StartsWith("EMAIL_CALENDAR_", StringComparison.Ordinal)).Select(value => value.Code));
        Assert.All(expectations.Where(value => value[0] == '='), value => Assert.Contains(value.Substring(1), written));
        Assert.All(expectations.Where(value => value[0] == '!'), value =>
            Assert.DoesNotContain(written, line => line.StartsWith(value.Substring(1), StringComparison.Ordinal)));
        if (expectations.Contains("created")) Assert.Equal(new DateTimeOffset(2026, 7, 10, 8, 0, 0, TimeSpan.Zero), stored.MessageMetadata.CreatedDate);

        // Whatever the row is about, the people of the mail and the times of the calendar stay as they were.
        if (headers.Length > 0) Assert.Equal(source.From!.ToString(), stored.From!.ToString());
        Assert.Equal(source.Recipients.Select(value => value.Kind + value.Address.ToString()), stored.Recipients.Select(value => value.Kind + value.Address.ToString()));
        Assert.Equal(source.MessageId, stored.MessageId);
        if (headers.Contains("Sender:")) Assert.Equal(source.Sender!.ToString(), stored.Sender!.ToString());
        bool hasOtherEnds = expected.Contains(EndFollowsClock);
        if (component == "VEVENT") Assert.Equal(Expand(IcsDocument.Parse(calendar), hasOtherEnds), Expand(exported, hasOtherEnds));
    }

    [Fact]
    public void ChangedOccurrencesWithTheTextOfTheSeriesAreNotReportedAsLoss() {
        string Changed(string day, string lines) => "BEGIN:VEVENT\r\nUID:text@example.com\r\nDTSTAMP:20260701T080000Z\r\nRECURRENCE-ID:" + day + "T080000Z\r\nDTSTART:" + day +
            "T100000Z\r\nDTEND:" + day + "T110000Z\r\nSUMMARY:Planning\r\n" + lines + "END:VEVENT\r\n";
        byte[] source = System.Text.Encoding.ASCII.GetBytes("From: ann@example.com\r\nMIME-Version: 1.0\r\nContent-Type: text/calendar; charset=utf-8\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:text@example.com\r\nDTSTAMP:20260701T080000Z\r\nDTSTART:20260706T080000Z\r\nDTEND:20260706T090000Z\r\n" +
            "RRULE:FREQ=DAILY;COUNT=5\r\nSUMMARY:Planning\r\nDESCRIPTION:Agenda\r\nEND:VEVENT\r\n" +
            Changed("20260707", "") + Changed("20260708", "DESCRIPTION:Agenda\r\n") + "END:VCALENDAR\r\n");

        EmailReadResult result = new EmailDocumentReader().ReadDocument(source);

        Assert.Equal(2, result.Document.Appointment!.Recurrence!.Exceptions.Count);
        Assert.All(result.Document.Appointment.Recurrence.Exceptions, exception => Assert.Null(exception.Description));
        using var message = new MemoryStream();
        Assert.DoesNotContain(new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report }).Write(result.Document, message, EmailFileFormat.OutlookMsg).Diagnostics.Select(diagnostic => (diagnostic.Code, diagnostic.LossKind))
            .Concat(result.Diagnostics.Select(diagnostic => (diagnostic.Code, diagnostic.LossKind))), diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None);
        // The calendar for other programs still has the text in every occurrence.
        Assert.All(EmailPortableContentExport.ToCalendar(new EmailDocumentReader().ReadDocument(message.ToArray()).Document).Document.GetComponents("VEVENT"), value => Assert.Equal("Agenda", value.GetFirstProperty("DESCRIPTION")!.Value));
    }

#if NET
    [Fact]
    [Trait("Category", "Performance")]
    public void ChangedOccurrencesDoNotRepeatTheWorkForTheTextOfTheSeries() {
        const int occurrences = 60;
        string text = string.Concat(Enumerable.Repeat("Agenda ", 30_000));
        var calendar = new System.Text.StringBuilder("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:long@example.com\r\nDTSTAMP:20260701T080000Z\r\n" +
            "DTSTART:20260706T080000Z\r\nDTEND:20260706T090000Z\r\nRRULE:FREQ=DAILY;COUNT=" + occurrences + "\r\nSUMMARY:Planning\r\nDESCRIPTION:" + text + "\r\nEND:VEVENT\r\n");
        for (int index = 0; index < occurrences; index++) {
            string day = new DateTime(2026, 7, 6).AddDays(index).ToString("yyyyMMdd", CultureInfo.InvariantCulture);
            calendar.Append("BEGIN:VEVENT\r\nUID:long@example.com\r\nDTSTAMP:20260701T080000Z\r\nRECURRENCE-ID:" + day + "T080000Z\r\nDTSTART:" + day +
                "T100000Z\r\nDTEND:" + day + "T110000Z\r\nSUMMARY:Planning\r\nLOCATION:Room " + index + "\r\nEND:VEVENT\r\n");
        }
        byte[] source = System.Text.Encoding.ASCII.GetBytes("From: ann@example.com\r\nMIME-Version: 1.0\r\nContent-Type: text/calendar; charset=utf-8\r\n\r\n" + calendar + "END:VCALENDAR\r\n");

        long before = GC.GetAllocatedBytesForCurrentThread();
        using EmailDocument document = EmailDocument.Load(source);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.Equal(occurrences, document.Appointment!.Recurrence!.Exceptions.Count);
        // Reading the text once for each occurrence takes more than twenty times this.
        Assert.InRange(allocated, 0, 150L * text.Length);
    }
#endif

    private static string Format(ContentLineProperty property) => string.Concat(property.Name, string.Concat(property.Parameters
        .OrderBy(value => value.Name, StringComparer.Ordinal).Select(value => ";" + value.Name + "=" + string.Join(",", value.Values))), ":", property.Value);

    private static string[] Expand(IcsDocument calendar, bool onlyStarts) => calendar.ExpandOccurrences(new DateTimeOffset(2020, 1, 1, 0, 0, 0, TimeSpan.Zero),
        new DateTimeOffset(2045, 1, 1, 0, 0, 0, TimeSpan.Zero)).Occurrences
        .Select(value => value.StartInstant.UtcDateTime.ToString("s", CultureInfo.InvariantCulture) +
            (onlyStarts ? "" : "/" + value.EndInstant.UtcDateTime.ToString("s", CultureInfo.InvariantCulture))).ToArray();
}
