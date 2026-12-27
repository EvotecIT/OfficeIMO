using System.Globalization;

namespace OfficeIMO.Email.Tests;

public sealed class IcsOccurrenceExpansionTests {
    private const string NewYork =
        "BEGIN:VTIMEZONE\r\nTZID:America/New_York\r\n" +
        "BEGIN:DAYLIGHT\r\nDTSTART:19870405T020000\r\nRRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU;UNTIL=20060402T070000Z\r\n" +
        "TZOFFSETFROM:-0500\r\nTZOFFSETTO:-0400\r\nEND:DAYLIGHT\r\n" +
        "BEGIN:DAYLIGHT\r\nDTSTART:20070311T020000\r\nRRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU\r\n" +
        "TZOFFSETFROM:-0500\r\nTZOFFSETTO:-0400\r\nEND:DAYLIGHT\r\n" +
        "BEGIN:STANDARD\r\nDTSTART:19671029T020000\r\nRRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU;UNTIL=20061029T060000Z\r\n" +
        "TZOFFSETFROM:-0400\r\nTZOFFSETTO:-0500\r\nEND:STANDARD\r\n" +
        "BEGIN:STANDARD\r\nDTSTART:20071104T020000\r\nRRULE:FREQ=YEARLY;BYMONTH=11;BYDAY=1SU\r\n" +
        "TZOFFSETFROM:-0400\r\nTZOFFSETTO:-0500\r\nEND:STANDARD\r\nEND:VTIMEZONE\r\n";

    /// <summary>
    /// The examples of RFC 5545 section 3.8.5.3 with the dates and EDT (-4) or EST (-5) labels the RFC lists. Where the
    /// RFC ends a list with "...", the window ends after the last listed date. Each entry is "year-month offset: days".
    /// </summary>
    [Theory]
    [InlineData("19970902T090000", "FREQ=DAILY;COUNT=10", 2100, "1997-9 -4: 2-11")]
    [InlineData("19970902T090000", "FREQ=DAILY;UNTIL=19971224T000000Z", 2100,
        "1997-9 -4: 2-30; 1997-10 -4: 1-25; 1997-10 -5: 26-31; 1997-11 -5: 1-30; 1997-12 -5: 1-23")]
    [InlineData("19970902T090000", "FREQ=DAILY;INTERVAL=2", 19971204,
        "1997-9 -4: 2,4,6,8,10,12,14,16,18,20,22,24,26,28,30; 1997-10 -4: 2,4,6,8,10,12,14,16,18,20,22,24; " +
        "1997-10 -5: 26,28,30; 1997-11 -5: 1,3,5,7,9,11,13,15,17,19,21,23,25,27,29; 1997-12 -5: 1,3")]
    [InlineData("19970902T090000", "FREQ=DAILY;INTERVAL=10;COUNT=5", 2100, "1997-9 -4: 2,12,22; 1997-10 -4: 2,12")]
    [InlineData("19980101T090000", "FREQ=YEARLY;UNTIL=20000131T140000Z;BYMONTH=1;BYDAY=SU,MO,TU,WE,TH,FR,SA", 2100,
        "1998-1 -5: 1-31; 1999-1 -5: 1-31; 2000-1 -5: 1-31")]
    [InlineData("19980101T090000", "FREQ=DAILY;UNTIL=20000131T140000Z;BYMONTH=1", 2100,
        "1998-1 -5: 1-31; 1999-1 -5: 1-31; 2000-1 -5: 1-31")]
    [InlineData("19970902T090000", "FREQ=WEEKLY;COUNT=10", 2100,
        "1997-9 -4: 2,9,16,23,30; 1997-10 -4: 7,14,21; 1997-10 -5: 28; 1997-11 -5: 4")]
    [InlineData("19970902T090000", "FREQ=WEEKLY;UNTIL=19971224T000000Z", 2100,
        "1997-9 -4: 2,9,16,23,30; 1997-10 -4: 7,14,21; 1997-10 -5: 28; 1997-11 -5: 4,11,18,25; 1997-12 -5: 2,9,16,23")]
    [InlineData("19970902T090000", "FREQ=WEEKLY;INTERVAL=2;WKST=SU", 19980218,
        "1997-9 -4: 2,16,30; 1997-10 -4: 14; 1997-10 -5: 28; 1997-11 -5: 11,25; 1997-12 -5: 9,23; " +
        "1998-1 -5: 6,20; 1998-2 -5: 3,17")]
    [InlineData("19970902T090000", "FREQ=WEEKLY;UNTIL=19971007T000000Z;WKST=SU;BYDAY=TU,TH", 2100,
        "1997-9 -4: 2,4,9,11,16,18,23,25,30; 1997-10 -4: 2")]
    [InlineData("19970902T090000", "FREQ=WEEKLY;COUNT=10;WKST=SU;BYDAY=TU,TH", 2100,
        "1997-9 -4: 2,4,9,11,16,18,23,25,30; 1997-10 -4: 2")]
    [InlineData("19970901T090000", "FREQ=WEEKLY;INTERVAL=2;UNTIL=19971224T000000Z;WKST=SU;BYDAY=MO,WE,FR", 2100,
        "1997-9 -4: 1,3,5,15,17,19,29; 1997-10 -4: 1,3,13,15,17; 1997-10 -5: 27,29,31; " +
        "1997-11 -5: 10,12,14,24,26,28; 1997-12 -5: 8,10,12,22")]
    [InlineData("19970902T090000", "FREQ=WEEKLY;INTERVAL=2;COUNT=8;WKST=SU;BYDAY=TU,TH", 2100,
        "1997-9 -4: 2,4,16,18,30; 1997-10 -4: 2,14,16")]
    [InlineData("19970905T090000", "FREQ=MONTHLY;COUNT=10;BYDAY=1FR", 2100,
        "1997-9 -4: 5; 1997-10 -4: 3; 1997-11 -5: 7; 1997-12 -5: 5; 1998-1 -5: 2; 1998-2 -5: 6; 1998-3 -5: 6; " +
        "1998-4 -5: 3; 1998-5 -4: 1; 1998-6 -4: 5")]
    [InlineData("19970905T090000", "FREQ=MONTHLY;UNTIL=19971224T000000Z;BYDAY=1FR", 2100,
        "1997-9 -4: 5; 1997-10 -4: 3; 1997-11 -5: 7; 1997-12 -5: 5")]
    [InlineData("19970907T090000", "FREQ=MONTHLY;INTERVAL=2;COUNT=10;BYDAY=1SU,-1SU", 2100,
        "1997-9 -4: 7,28; 1997-11 -5: 2,30; 1998-1 -5: 4,25; 1998-3 -5: 1,29; 1998-5 -4: 3,31")]
    [InlineData("19970922T090000", "FREQ=MONTHLY;COUNT=6;BYDAY=-2MO", 2100,
        "1997-9 -4: 22; 1997-10 -4: 20; 1997-11 -5: 17; 1997-12 -5: 22; 1998-1 -5: 19; 1998-2 -5: 16")]
    [InlineData("19970928T090000", "FREQ=MONTHLY;BYMONTHDAY=-3", 19980301,
        "1997-9 -4: 28; 1997-10 -5: 29; 1997-11 -5: 28; 1997-12 -5: 29; 1998-1 -5: 29; 1998-2 -5: 26")]
    [InlineData("19970902T090000", "FREQ=MONTHLY;COUNT=10;BYMONTHDAY=2,15", 2100,
        "1997-9 -4: 2,15; 1997-10 -4: 2,15; 1997-11 -5: 2,15; 1997-12 -5: 2,15; 1998-1 -5: 2,15")]
    [InlineData("19970930T090000", "FREQ=MONTHLY;COUNT=10;BYMONTHDAY=1,-1", 2100,
        "1997-9 -4: 30; 1997-10 -4: 1; 1997-10 -5: 31; 1997-11 -5: 1,30; 1997-12 -5: 1,31; 1998-1 -5: 1,31; 1998-2 -5: 1")]
    [InlineData("19970910T090000", "FREQ=MONTHLY;INTERVAL=18;COUNT=10;BYMONTHDAY=10,11,12,13,14,15", 2100,
        "1997-9 -4: 10-15; 1999-3 -5: 10-13")]
    [InlineData("19970902T090000", "FREQ=MONTHLY;INTERVAL=2;BYDAY=TU", 19980401,
        "1997-9 -4: 2,9,16,23,30; 1997-11 -5: 4,11,18,25; 1998-1 -5: 6,13,20,27; 1998-3 -5: 3,10,17,24,31")]
    [InlineData("19970610T090000", "FREQ=YEARLY;COUNT=10;BYMONTH=6,7", 2100,
        "1997-6 -4: 10; 1997-7 -4: 10; 1998-6 -4: 10; 1998-7 -4: 10; 1999-6 -4: 10; 1999-7 -4: 10; " +
        "2000-6 -4: 10; 2000-7 -4: 10; 2001-6 -4: 10; 2001-7 -4: 10")]
    [InlineData("19970310T090000", "FREQ=YEARLY;INTERVAL=2;COUNT=10;BYMONTH=1,2,3", 2100,
        "1997-3 -5: 10; 1999-1 -5: 10; 1999-2 -5: 10; 1999-3 -5: 10; 2001-1 -5: 10; 2001-2 -5: 10; 2001-3 -5: 10; " +
        "2003-1 -5: 10; 2003-2 -5: 10; 2003-3 -5: 10")]
    [InlineData("19970101T090000", "FREQ=YEARLY;INTERVAL=3;COUNT=10;BYYEARDAY=1,100,200", 2100,
        "1997-1 -5: 1; 1997-4 -4: 10; 1997-7 -4: 19; 2000-1 -5: 1; 2000-4 -4: 9; 2000-7 -4: 18; " +
        "2003-1 -5: 1; 2003-4 -4: 10; 2003-7 -4: 19; 2006-1 -5: 1")]
    [InlineData("19970519T090000", "FREQ=YEARLY;BYDAY=20MO", 20000101,
        "1997-5 -4: 19; 1998-5 -4: 18; 1999-5 -4: 17")]
    [InlineData("19970512T090000", "FREQ=YEARLY;BYWEEKNO=20;BYDAY=MO", 20000101,
        "1997-5 -4: 12; 1998-5 -4: 11; 1999-5 -4: 17")]
    [InlineData("19970313T090000", "FREQ=YEARLY;BYMONTH=3;BYDAY=TH", 20000101,
        "1997-3 -5: 13,20,27; 1998-3 -5: 5,12,19,26; 1999-3 -5: 4,11,18,25")]
    [InlineData("19970605T090000", "FREQ=YEARLY;BYDAY=TH;BYMONTH=6,7,8", 20000101,
        "1997-6 -4: 5,12,19,26; 1997-7 -4: 3,10,17,24,31; 1997-8 -4: 7,14,21,28; 1998-6 -4: 4,11,18,25; " +
        "1998-7 -4: 2,9,16,23,30; 1998-8 -4: 6,13,20,27; 1999-6 -4: 3,10,17,24; 1999-7 -4: 1,8,15,22,29; " +
        "1999-8 -4: 5,12,19,26")]
    [InlineData("19970902T090000", "FREQ=MONTHLY;BYDAY=FR;BYMONTHDAY=13\r\nEXDATE;TZID=America/New_York:19970902T090000",
        20001101, "1998-2 -5: 13; 1998-3 -5: 13; 1998-11 -5: 13; 1999-8 -4: 13; 2000-10 -4: 13")]
    [InlineData("19970913T090000", "FREQ=MONTHLY;BYDAY=SA;BYMONTHDAY=7,8,9,10,11,12,13", 19980701,
        "1997-9 -4: 13; 1997-10 -4: 11; 1997-11 -5: 8; 1997-12 -5: 13; 1998-1 -5: 10; 1998-2 -5: 7; 1998-3 -5: 7; " +
        "1998-4 -4: 11; 1998-5 -4: 9; 1998-6 -4: 13")]
    [InlineData("19961105T090000", "FREQ=YEARLY;INTERVAL=4;BYMONTH=11;BYDAY=TU;BYMONTHDAY=2,3,4,5,6,7,8", 20050101,
        "1996-11 -5: 5; 2000-11 -5: 7; 2004-11 -5: 2")]
    [InlineData("19970904T090000", "FREQ=MONTHLY;COUNT=3;BYDAY=TU,WE,TH;BYSETPOS=3", 2100,
        "1997-9 -4: 4; 1997-10 -4: 7; 1997-11 -5: 6")]
    [InlineData("19970929T090000", "FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-2", 19980401,
        "1997-9 -4: 29; 1997-10 -5: 30; 1997-11 -5: 27; 1997-12 -5: 30; 1998-1 -5: 29; 1998-2 -5: 26; 1998-3 -5: 30")]
    [InlineData("19970805T090000", "FREQ=WEEKLY;INTERVAL=2;COUNT=4;BYDAY=TU,SU;WKST=MO", 2100, "1997-8 -4: 5,10,19,24")]
    [InlineData("19970805T090000", "FREQ=WEEKLY;INTERVAL=2;COUNT=4;BYDAY=TU,SU;WKST=SU", 2100, "1997-8 -4: 5,17,19,31")]
    [InlineData("20070115T090000", "FREQ=MONTHLY;BYMONTHDAY=15,30;COUNT=5", 2100,
        "2007-1 -5: 15,30; 2007-2 -5: 15; 2007-3 -4: 15,30")]
    public void ExpandsRfc5545DateExamples(string start, string rule, int windowEnd, string expected) {
        IcsOccurrenceExpansionResult result = Expand(NewYork + Event("DTSTART;TZID=America/New_York:" + start,
            "RRULE:" + rule), "19600101", windowEnd < 9999 ? windowEnd + "0101" : windowEnd.ToString(CultureInfo.InvariantCulture));

        Assert.Equal(ParseDates(expected), result.Occurrences.Select(item => item.StartInstant.ToString("yyyy-MM-dd'T'HH:mmzzz",
            CultureInfo.InvariantCulture)));
        Assert.Empty(result.Diagnostics);
        Assert.False(result.WasTruncated);
    }

    /// <summary>
    /// The sub-daily examples of the same section. The first one's published UNTIL, 17:00Z, is 13:00 EDT and contradicts
    /// both its title and its listed times; 21:00Z is the 5:00 PM the title names.
    /// </summary>
    [Theory]
    [InlineData("FREQ=HOURLY;INTERVAL=3;UNTIL=19970902T210000Z", "09:00,12:00,15:00")]
    [InlineData("FREQ=MINUTELY;INTERVAL=15;COUNT=6", "09:00,09:15,09:30,09:45,10:00,10:15")]
    [InlineData("FREQ=MINUTELY;INTERVAL=90;COUNT=4", "09:00,10:30,12:00,13:30")]
    public void ExpandsRfc5545TimeExamples(string rule, string expected) {
        IcsOccurrenceExpansionResult result = Expand(NewYork + Event(
            "DTSTART;TZID=America/New_York:19970902T090000", "RRULE:" + rule), "19970101", "21000101");

        Assert.Equal(expected, string.Join(",", result.Occurrences.Select(item => item.Start.Value.ToString("HH:mm",
            CultureInfo.InvariantCulture))));
        Assert.All(result.Occurrences, item => Assert.Equal(new DateTime(1997, 9, 2), item.Start.Value.Date));
    }

    [Theory]
    [InlineData("FREQ=DAILY;BYHOUR=9,10,11,12,13,14,15,16;BYMINUTE=0,20,40")]
    [InlineData("FREQ=MINUTELY;INTERVAL=20;BYHOUR=9,10,11,12,13,14,15,16")]
    public void ExpandsRfc5545TwentyMinuteExample(string rule) {
        IcsOccurrenceExpansionResult result = Expand(NewYork + Event(
            "DTSTART;TZID=America/New_York:19970902T090000", "RRULE:" + rule), "19970902", "19970904");

        IEnumerable<DateTime> expected = from day in new[] { 2, 3 }
                                         from slot in Enumerable.Range(0, 24)
                                         select new DateTime(1997, 9, day, 9, 0, 0).AddMinutes(slot * 20);
        Assert.Equal(expected, result.Occurrences.Select(item => item.Start.Value));
    }

    [Theory]
    // The evaluation example of section 3.3.10.
    [InlineData("19970105T083000", "FREQ=YEARLY;INTERVAL=2;BYMONTH=1;BYDAY=SU;BYHOUR=8,9;BYMINUTE=30;COUNT=9",
        "19970105T083000,19970105T093000,19970112T083000,19970112T093000,19970119T083000,19970119T093000," +
        "19970126T083000,19970126T093000,19990103T083000")]
    // ISO week 53 exists in 2020 and 2026; -1 names the last week of every year.
    [InlineData("20201231T080000", "FREQ=YEARLY;BYWEEKNO=53;BYDAY=TH;COUNT=2", "20201231T080000,20261231T080000")]
    [InlineData("20201231T080000", "FREQ=YEARLY;BYWEEKNO=-1;BYDAY=TH;COUNT=3",
        "20201231T080000,20211230T080000,20221229T080000")]
    // Without BYDAY the weekday of a numbered week comes from DTSTART.
    [InlineData("20260513T080000", "FREQ=YEARLY;BYWEEKNO=20;COUNT=2", "20260513T080000,20270519T080000")]
    // Monday of week 1 can fall in the previous calendar year.
    [InlineData("20241230T080000", "FREQ=YEARLY;BYWEEKNO=1;BYDAY=MO;COUNT=3",
        "20241230T080000,20251229T080000,20270104T080000")]
    [InlineData("20231231T080000", "FREQ=YEARLY;BYYEARDAY=-1,366;COUNT=3",
        "20231231T080000,20241231T080000,20251231T080000")]
    [InlineData("20240229T080000", "FREQ=YEARLY;COUNT=3", "20240229T080000,20280229T080000,20320229T080000")]
    [InlineData("20260131T080000", "FREQ=MONTHLY;COUNT=4", "20260131T080000,20260331T080000,20260531T080000,20260731T080000")]
    [InlineData("20260101T000000", "FREQ=SECONDLY;INTERVAL=45;COUNT=3", "20260101T000000,20260101T000045,20260101T000130")]
    [InlineData("20260101T000000", "FREQ=SECONDLY;BYSECOND=0,30;BYMINUTE=0;BYHOUR=12;BYMONTHDAY=15;COUNT=4",
        "20260101T000000,20260115T120000,20260115T120030,20260215T120000")]
    [InlineData("20260101T000000", "FREQ=HOURLY;BYYEARDAY=-1;BYHOUR=22,23;BYMINUTE=15,45;BYSETPOS=-1;COUNT=3",
        "20260101T000000,20261231T224500,20261231T234500")]
    [InlineData("20260101T120000", "FREQ=DAILY;BYHOUR=6,18;BYSETPOS=2;COUNT=3",
        "20260101T120000,20260101T180000,20260102T180000")]
    // The clock has no leap seconds, so second 60 is second 59.
    [InlineData("20260101T000059", "FREQ=MINUTELY;BYSECOND=59,60;COUNT=2", "20260101T000059,20260101T000159")]
    public void AppliesRuleParts(string start, string rule, string expected) {
        IcsOccurrenceExpansionResult result = Expand(Event("DTSTART:" + start, "RRULE:" + rule), "19000101", "21000101");

        Assert.Equal(expected, Starts(result));
        Assert.All(result.Occurrences, item => Assert.Equal(IcsTemporalValueKind.FloatingDateTime, item.Start.Kind));
        Assert.Empty(result.Diagnostics);
    }

    [Theory]
    [InlineData(NewYork)]
    [InlineData("")]
    public void SkippedLocalTimeMovesForwardAndRepeatedLocalTimeIsTheFirst(string timeZone) {
        // 2:30 does not exist on 2026-03-08 and 1:30 occurs twice on 2026-11-01.
        string content = timeZone +
            Event("DTSTART;TZID=America/New_York:20260307T023000", "RRULE:FREQ=DAILY;COUNT=3") +
            Event("DTSTART;TZID=America/New_York:20261031T013000", "RRULE:FREQ=DAILY;COUNT=3");

        IcsOccurrenceExpansionResult result = Expand(content, "20260101", "20270101");

        Assert.Equal(new[] {
            "2026-03-07T02:30:00-05:00", "2026-03-08T03:30:00-04:00", "2026-03-09T02:30:00-04:00",
            "2026-10-31T01:30:00-04:00", "2026-11-01T01:30:00-04:00", "2026-11-02T01:30:00-05:00"
        }, result.Occurrences.Select(Instant));
        Assert.Equal(new DateTime(2026, 3, 8, 2, 30, 0), result.Occurrences[1].RecurrenceId.Value);
        Assert.Equal(new DateTime(2026, 3, 8, 3, 30, 0), result.Occurrences[1].Start.Value);

        IcsOccurrenceExpansionResult omitted = Expand(content, "20260101", "20260401",
            new IcsOccurrenceExpansionOptions { OmitSkippedLocalTimes = true });
        Assert.Equal("20260307T023000,20260309T023000,20260310T023000", Starts(omitted));
    }

    [Fact]
    public void OmittingSkippedTimesCoversDatesAndChangesToo() {
        var omit = new IcsOccurrenceExpansionOptions { OmitSkippedLocalTimes = true };
        string start = NewYork + Event("DTSTART;TZID=America/New_York:20260308T023000");
        string date = NewYork + Event("DTSTART;TZID=America/New_York:20260307T023000", "RDATE;TZID=America/New_York:20260308T023000");
        string change = NewYork +
            Component("VEVENT", "UID:s\r\nDTSTART;TZID=America/New_York:20260308T090000\r\nRRULE:FREQ=DAILY;COUNT=2\r\n") +
            Component("VEVENT", "UID:s\r\nRECURRENCE-ID;TZID=America/New_York:20260308T090000\r\nDTSTART;TZID=America/New_York:20260308T023000\r\n");

        Assert.Equal("20260308T033000", Starts(Expand(start, "20260301", "20260401")));
        Assert.Equal("", Starts(Expand(start, "20260301", "20260401", omit)));
        Assert.Equal("20260307T023000,20260308T033000", Starts(Expand(date, "20260301", "20260401")));
        Assert.Equal("20260307T023000", Starts(Expand(date, "20260301", "20260401", omit)));
        Assert.Equal("20260308T033000,20260309T090000", Starts(Expand(change, "20260301", "20260401")));
        Assert.Equal("20260309T090000", Starts(Expand(change, "20260301", "20260401", omit)));
    }

    [Theory]
    [InlineData("20260601T000000", "20260603T000000")]
    [InlineData("20260602T103000", "20260602T110000")]
    public void PeriodSetsTheLengthOfAnOccurrenceTheSeriesAlreadyHas(string from, string to) {
        // The periods repeat DTSTART, a rule occurrence and an earlier RDATE.
        IcsDocument document = IcsDocument.Parse(Calendar(Event("DTSTART:20260601T090000Z", "DURATION:PT1H",
            "RRULE:FREQ=DAILY;COUNT=2", "RDATE:20260602T100000Z",
            "RDATE;VALUE=PERIOD:20260601T090000Z/PT3H,20260602T090000Z/PT3H,20260602T100000Z/PT2H")));

        IcsOccurrenceExpansionResult result = document.ExpandOccurrences(Time(from), Time(to));

        string[] expected = { "20260601T120000", "20260602T120000", "20260602T120000" };
        Assert.Equal(from == "20260601T000000" ? expected : expected.Skip(1), result.Occurrences.Select(item =>
            item.End.Value.ToString("yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture)));

        static DateTimeOffset Time(string value) => new DateTimeOffset(DateTime.ParseExact(value, "yyyyMMdd'T'HHmmss",
            CultureInfo.InvariantCulture), TimeSpan.Zero);
    }

    [Fact]
    public void NominalPeriodFollowsTheClockItIsWrittenIn() {
        // One New York day across the change to daylight time is 23 hours, although the series is in UTC.
        IcsOccurrence occurrence = Assert.Single(Expand(Event("DTSTART:20260307T140000Z",
            "RDATE;VALUE=PERIOD;TZID=America/New_York:20260307T090000/P1D"), "20260301", "20260401").Occurrences);

        Assert.Equal(new DateTimeOffset(2026, 3, 8, 13, 0, 0, TimeSpan.Zero), occurrence.EndInstant);
    }

    [Fact]
    public void PeriodThatEndsBeforeItsMovedStartIsReportedAndIgnored() {
        // 02:30 does not exist and moves to 03:30, after the end of the period.
        IcsOccurrenceExpansionResult result = Expand(Event("DTSTART;TZID=America/New_York:20260308T023000", "DURATION:PT1H",
            "RDATE;VALUE=PERIOD;TZID=America/New_York:20260308T023000/20260308T030000"), "20260301", "20260401");

        IcsOccurrence occurrence = Assert.Single(result.Occurrences);
        Assert.Equal(TimeSpan.FromHours(1), occurrence.EndInstant - occurrence.StartInstant);
        Assert.Equal("ICAL_TEMPORAL_VALUE_INVALID", Assert.Single(result.Diagnostics).Code);
    }

    [Fact]
    public void ChangesThatMoveTwoOccurrencesToOneTimeKeepBoth() {
        string content = Component("VEVENT", "UID:s\r\nDTSTART:20260101T090000Z\r\nRRULE:FREQ=DAILY;COUNT=6\r\n") +
            Component("VEVENT", "UID:s\r\nRECURRENCE-ID;RANGE=THISANDFUTURE:20260102T090000Z\r\nDTSTART:20260101T090000Z\r\n") +
            Component("VEVENT", "UID:s\r\nRECURRENCE-ID;RANGE=THISANDFUTURE:20260105T090000Z\r\nDTSTART:20260102T090000Z\r\n");

        IcsOccurrenceExpansionResult result = Expand(content, "20260103", "20260104");

        Assert.Equal(new[] { 4, 6 }, result.Occurrences.Select(item => item.RecurrenceId.Value.Day).OrderBy(day => day));
        Assert.All(result.Occurrences, item => Assert.Equal(new DateTime(2026, 1, 3, 9, 0, 0), item.Start.Value));
    }

    [Fact]
    public void DateOnlyChangeWithoutStartKeepsTheTimeOfTheSeries() {
        string content = Component("VEVENT", "UID:s\r\nDTSTART:20260601T090000Z\r\nRRULE:FREQ=DAILY;COUNT=3\r\n") +
            Component("VEVENT", "UID:s\r\nRECURRENCE-ID;VALUE=DATE:20260602\r\nSTATUS:CANCELLED\r\n");

        IcsOccurrenceExpansionResult result = Expand(content, "20260601", "20260701");

        Assert.Equal("20260601T090000,20260602T090000,20260603T090000", Starts(result));
        Assert.Equal(new[] { false, true, false }, result.Occurrences.Select(item => item.IsCanceled));
        Assert.Equal(IcsTemporalValueKind.Date, result.Occurrences[1].RecurrenceId.Kind);
        Assert.Equal("ICAL_RECURRENCE_ID_TYPE_MISMATCH", Assert.Single(result.Diagnostics).Code);
    }

    [Fact]
    public void DateOnlyChangeReplacesOneOccurrenceOfTheDay() {
        IcsOccurrenceExpansionResult result = Expand(Event("UID:h", "DTSTART:20260601T090000Z", "RRULE:FREQ=HOURLY;COUNT=4") +
            Event("UID:h", "RECURRENCE-ID;VALUE=DATE:20260601", "DTSTART:20260601T200000Z"), "20260601", "20260701");

        Assert.Equal("20260601T100000,20260601T110000,20260601T120000,20260601T200000", Starts(result));
    }

    [Fact]
    public void DateAndTimeFormsOfOneRecurrenceIdAreRevisionsOfOneChange() {
        IcsOccurrenceExpansionResult result = Expand(Event("UID:r", "DTSTART:20260601T090000Z", "RRULE:FREQ=DAILY;COUNT=2") +
            Event("UID:r", "RECURRENCE-ID:20260602T090000Z", "SEQUENCE:2", "DTSTART:20260602T150000Z") +
            Event("UID:r", "RECURRENCE-ID;VALUE=DATE:20260602", "SEQUENCE:1", "DTSTART:20260602T120000Z"), "20260601", "20260701");

        Assert.Equal("20260601T090000,20260602T150000", Starts(result));
    }

    [Theory]
    [InlineData("20260602T000000Z")]
    [InlineData("20260602T150000")]
    public void TimedChangeOfADateSeriesIsMatchedByItsDate(string recurrenceId) {
        IcsOccurrenceExpansionResult result = Expand(Event("UID:d", "DTSTART;VALUE=DATE:20260601", "RRULE:FREQ=DAILY;COUNT=3") +
            Event("UID:d", "RECURRENCE-ID:" + recurrenceId, "STATUS:CANCELLED"), "20260601", "20260701");

        Assert.Equal("20260601T000000,20260602T000000,20260603T000000", Starts(result));
        Assert.Equal(new[] { false, true, false }, result.Occurrences.Select(item => item.IsCanceled));
        Assert.Equal("ICAL_RECURRENCE_ID_TYPE_MISMATCH", Assert.Single(result.Diagnostics).Code);
    }

    [Fact]
    public void ChangeWithoutStartOrEndKeepsTheLengthOfTheSeries() {
        // The cancelled occurrence starts before the window and lasts into it, as the others do.
        IcsOccurrence occurrence = Assert.Single(Expand(Event("UID:n", "DTSTART:20260601T220000Z", "DURATION:PT4H",
                "RRULE:FREQ=DAILY;COUNT=1") + Event("UID:n", "RECURRENCE-ID:20260601T220000Z", "STATUS:CANCELLED"),
            "20260602", "20260603").Occurrences);

        Assert.True(occurrence.IsCanceled);
        Assert.Equal(TimeSpan.FromHours(4), occurrence.EndInstant - occurrence.StartInstant);
    }

    [Theory]
    [InlineData("20260307T120000")]
    [InlineData("20260307T170000Z")]
    public void ChangeWithoutStartFollowsTheClockOfTheSeries(string recurrenceId) {
        // One New York day across the change to daylight time is 23 hours.
        TimeZoneInfo floating = TimeZoneInfo.CreateCustomTimeZone("Plus two", TimeSpan.FromHours(2), "Plus two", "Plus two");
        IcsOccurrence occurrence = Assert.Single(Expand(NewYork +
            Event("UID:z", "DTSTART;TZID=America/New_York:20260307T120000", "DURATION:P1D", "RRULE:FREQ=DAILY;COUNT=1") +
            Event("UID:z", "RECURRENCE-ID:" + recurrenceId, "STATUS:CANCELLED"), "20260301", "20260401",
            new IcsOccurrenceExpansionOptions { FloatingTimeZone = floating }).Occurrences);

        Assert.True(occurrence.IsCanceled);
        Assert.Equal("2026-03-07T12:00:00-05:00", Instant(occurrence));
        Assert.Equal(TimeSpan.FromHours(23), occurrence.EndInstant - occurrence.StartInstant);
    }

    [Theory]
    [InlineData("20240101T090000Z", 1, "20240101", "20290102", "20240101T090000,20251229T090000,20280103T090000")]
    [InlineData("20241230T090000Z", 1, "20240101", "20290102", "20241230T090000,20270104T090000,20290101T090000")]
    [InlineData("20240101T090000Z", 1, "20251229", "20251230", "20251229T090000")]
    [InlineData("20270101T090000Z", 20, "20270101", "20300101", "20270101T090000,20270517T090000,20290514T090000")]
    public void NumberedWeeksBelongToTheirOwnYear(string start, int week, string from, string to, string expected) {
        // Week 1 of 2026 starts in December 2025. The second case starts in week 1 of 2025.
        // The last one starts in week 53 of 2026, which its rule does not name, so 2027 is its first year.
        Assert.Equal(expected, Starts(Expand(Event("DTSTART:" + start,
            "RRULE:FREQ=YEARLY;INTERVAL=2;BYDAY=MO;UNTIL=20291231T000000Z;BYWEEKNO=" + week.ToString(CultureInfo.InvariantCulture)), from, to)));
    }

    [Fact]
    public void OmittedStartNeitherCountsNorHidesTheTimeItWouldMoveTo() {
        IcsOccurrenceExpansionResult result = Expand(NewYork + Event("DTSTART;TZID=America/New_York:20260308T023000",
            "RRULE:FREQ=HOURLY;COUNT=2"), "20260301", "20260401", new IcsOccurrenceExpansionOptions { OmitSkippedLocalTimes = true });

        Assert.Equal("20260308T033000,20260308T043000", Starts(result));
    }

    [Fact]
    public void OmittingSkippedTimesKeepsDatesWhoseMidnightIsSkipped() {
        TimeZoneInfo.AdjustmentRule rule = TimeZoneInfo.AdjustmentRule.CreateAdjustmentRule(new DateTime(2026, 1, 1),
            new DateTime(2026, 12, 31), TimeSpan.FromHours(1),
            TimeZoneInfo.TransitionTime.CreateFixedDateRule(new DateTime(1, 1, 1, 0, 0, 0), 6, 2),
            TimeZoneInfo.TransitionTime.CreateFixedDateRule(new DateTime(1, 1, 1, 0, 0, 0), 10, 1));
        TimeZoneInfo zone = TimeZoneInfo.CreateCustomTimeZone("Midnight", TimeSpan.Zero, "Midnight", "Standard", "Daylight",
            new[] { rule });

        IcsOccurrenceExpansionResult result = Expand(Event("DTSTART;VALUE=DATE:20260601", "RRULE:FREQ=DAILY;COUNT=3"),
            "20260501", "20260701", new IcsOccurrenceExpansionOptions { OmitSkippedLocalTimes = true, FloatingTimeZone = zone });

        Assert.Equal("20260601T000000,20260602T000000,20260603T000000", Starts(result));
    }

    [Fact]
    public void TaskWithOnlyADueDateEndsOnThatDate() {
        IcsOccurrence task = Assert.Single(Expand(Component("VTODO", "UID:t\r\nDUE;VALUE=DATE:20260610\r\n"),
            "20260601", "20260701").Occurrences);

        Assert.Equal(IcsTemporalValue.Date(new DateTime(2026, 6, 10)), task.Start);
        Assert.Equal(task.Start, task.End);
    }

    [Fact]
    public void TimesMovedOntoAnotherOccurrenceCountOnce() {
        // 02:00 and 02:30 do not exist and land on 03:00 and 03:30, which the rule also names.
        IcsOccurrenceExpansionResult result = Expand(NewYork + Event("DTSTART;TZID=America/New_York:20260308T010000",
            "RRULE:FREQ=MINUTELY;INTERVAL=30;COUNT=6"), "20260101", "20270101");

        Assert.Equal("20260308T010000,20260308T013000,20260308T030000,20260308T033000,20260308T040000,20260308T043000",
            Starts(result));
    }

    [Fact]
    public void EmbeddedTimeZoneRulesTakePrecedenceAndMayBeCustom() {
        // Not a real zone: it moves by 90 minutes, on dates listed one by one, with an offset that has seconds.
        const string custom = "BEGIN:VTIMEZONE\r\nTZID:Custom\r\n" +
            "BEGIN:STANDARD\r\nDTSTART:20000101T000000\r\nTZOFFSETFROM:+001730\r\nTZOFFSETTO:+0100\r\nEND:STANDARD\r\n" +
            "BEGIN:DAYLIGHT\r\nDTSTART:20260601T020000\r\nRDATE:20270615T020000\r\nTZOFFSETFROM:+0100\r\nTZOFFSETTO:+0230\r\nEND:DAYLIGHT\r\n" +
            "BEGIN:STANDARD\r\nDTSTART:20260901T020000\r\nTZOFFSETFROM:+0230\r\nTZOFFSETTO:+0100\r\nEND:STANDARD\r\nEND:VTIMEZONE\r\n";

        IcsOccurrenceExpansionResult result = Expand(custom + Event("DTSTART;TZID=Custom:19991231T120000",
            "RDATE;TZID=Custom:20260531T120000,20260601T023000,20260601T120000,20260901T010000,20260902T120000,20270616T120000"),
            "19900101", "20280101");

        Assert.Equal(new[] {
            "1999-12-31T11:42:30Z", "2026-05-31T11:00:00Z", "2026-06-01T01:30:00Z", "2026-06-01T09:30:00Z",
            "2026-08-31T22:30:00Z", "2026-09-02T11:00:00Z", "2027-06-16T09:30:00Z"
        }, result.Occurrences.Select(item => item.StartInstant.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture)));
        Assert.Empty(result.Diagnostics);
    }

    [Fact]
    public void RecurrenceDatesExceptionsAndPeriodsFormOneSet() {
        IcsOccurrenceExpansionResult result = Expand(NewYork + Event("DTSTART;TZID=America/New_York:20260601T090000",
            "DTEND;TZID=America/New_York:20260601T100000",
            "RRULE:FREQ=DAILY;COUNT=4",
            "RDATE;TZID=America/New_York:20260602T090000,20260610T090000",
            "RDATE;VALUE=PERIOD:20260611T130000Z/PT3H,20260612T130000Z/20260612T133000Z",
            "EXDATE:20260603T130000Z",
            "EXDATE;TZID=America/New_York:20260604T090000"), "20260101", "20270101");

        Assert.Equal(new[] {
            "2026-06-01T09:00:00-04:00 60", "2026-06-02T09:00:00-04:00 60", "2026-06-10T09:00:00-04:00 60",
            "2026-06-11T13:00:00+00:00 180", "2026-06-12T13:00:00+00:00 30"
        }, result.Occurrences.Select(item => Instant(item) + " " +
            (item.EndInstant - item.StartInstant).TotalMinutes.ToString(CultureInfo.InvariantCulture)));
        Assert.Empty(result.Diagnostics);
    }

    [Fact]
    public void OverridesReplaceMoveAndCancelOccurrences() {
        const string series = "UID:series\r\n";
        string content = NewYork +
            Component("VEVENT", series + "DTSTART;TZID=America/New_York:20260601T090000\r\nDURATION:PT1H\r\nRRULE:FREQ=DAILY;COUNT=5\r\n") +
            // Moved into the window's last day from inside the series.
            Component("VEVENT", series + "RECURRENCE-ID;TZID=America/New_York:20260602T090000\r\nSEQUENCE:1\r\n" +
                "DTSTART;TZID=America/New_York:20260620T140000\r\nDURATION:PT2H\r\nSUMMARY:Moved\r\n") +
            Component("VEVENT", series + "RECURRENCE-ID;TZID=America/New_York:20260602T090000\r\nDTSTART;TZID=America/New_York:20260619T140000\r\n") +
            // The same instant written in UTC, cancelled without a DTSTART.
            Component("VEVENT", series + "RECURRENCE-ID:20260603T130000Z\r\nSTATUS:CANCELLED\r\n") +
            Component("VEVENT", "UID:other\r\nRECURRENCE-ID:20260604T130000Z\r\nDTSTART:20260604T150000Z\r\n");

        IcsOccurrenceExpansionResult result = Expand(content, "20260602", "20260621");

        Assert.Equal(new[] {
            "2026-06-03T09:00:00-04:00 override cancelled", "2026-06-04T09:00:00-04:00", "2026-06-04T15:00:00+00:00 override",
            "2026-06-05T09:00:00-04:00", "2026-06-20T14:00:00-04:00 override"
        }, result.Occurrences.Select(item => Instant(item) + (item.IsOverride ? " override" : "") +
            (item.IsCanceled ? " cancelled" : "")));
        IcsOccurrence moved = result.Occurrences.Last();
        Assert.Equal(new DateTime(2026, 6, 2, 9, 0, 0), moved.RecurrenceId.Value);
        Assert.Equal("Moved", moved.Component.GetFirstProperty("SUMMARY")!.Value);
        Assert.Equal(TimeSpan.FromHours(2), moved.EndInstant - moved.StartInstant);
    }

    [Fact]
    public void ThisAndFutureChangeMovesLaterOccurrencesByLocalTime() {
        string content = NewYork +
            Component("VEVENT", "UID:s\r\nDTSTART;TZID=America/New_York:20261019T090000\r\nDURATION:PT1H\r\nRRULE:FREQ=WEEKLY;COUNT=5\r\n") +
            // From October 26 one day earlier, at 11:00 and for two hours. The clock changes on November 1.
            Component("VEVENT", "UID:s\r\nRECURRENCE-ID;TZID=America/New_York;RANGE=THISANDFUTURE:20261026T090000\r\n" +
                "DTSTART;TZID=America/New_York:20261025T110000\r\nDURATION:PT2H\r\n") +
            Component("VEVENT", "UID:s\r\nRECURRENCE-ID;TZID=America/New_York:20261109T090000\r\nDTSTART;TZID=America/New_York:20261109T170000\r\n");

        IcsOccurrenceExpansionResult result = Expand(content, "20261001", "20261201");

        Assert.Equal(new[] {
            "2026-10-19T09:00:00-04:00 1", "2026-10-25T11:00:00-04:00 2", "2026-11-01T11:00:00-05:00 2",
            "2026-11-09T17:00:00-05:00 0", "2026-11-15T11:00:00-05:00 2"
        }, result.Occurrences.Select(item => Instant(item) + " " + (item.EndInstant - item.StartInstant).TotalHours
            .ToString(CultureInfo.InvariantCulture)));
        // The window is compared with the moved time, not with the time in the series.
        Assert.Equal("20261115T110000", Starts(Expand(content, "20261115", "20261116")));
        Assert.Empty(result.Diagnostics);
    }

    [Fact]
    public void DateSeriesUseCalendarDaysAndTheFloatingTimeZone() {
        string content = Event("DTSTART;VALUE=DATE:20260301", "DTEND;VALUE=DATE:20260303", "RRULE:FREQ=WEEKLY;UNTIL=20260315",
            "EXDATE;VALUE=DATE:20260308");
        TimeZoneInfo warsaw = TimeZoneInfo.FindSystemTimeZoneById("Central European Standard Time");

        IcsOccurrenceExpansionResult result = Expand(content, "20260101", "20270101",
            new IcsOccurrenceExpansionOptions { FloatingTimeZone = warsaw });

        Assert.Equal(new[] { "2026-03-01T00:00:00+01:00", "2026-03-15T00:00:00+01:00" }, result.Occurrences.Select(Instant));
        Assert.All(result.Occurrences, item => {
            Assert.Equal(IcsTemporalValueKind.Date, item.Start.Kind);
            Assert.Equal(item.Start.Value.AddDays(2), item.End.Value);
        });
    }

    [Fact]
    public void NominalDurationsFollowTheCalendarAndExactOnesDoNot() {
        // The night of 2026-03-07 is an hour shorter in New York.
        string content = NewYork +
            Event("DTSTART;TZID=America/New_York:20260301T120000", "DURATION:P1D", "RRULE:FREQ=WEEKLY;BYDAY=SA;COUNT=2") +
            Event("DTSTART;TZID=America/New_York:20260301T120000", "DTEND;TZID=America/New_York:20260302T120000",
                "RRULE:FREQ=WEEKLY;BYDAY=SA;COUNT=2");

        IcsOccurrenceExpansionResult result = Expand(content, "20260307", "20260309");

        Assert.Equal(new[] { "20260308T120000", "20260308T130000" }, result.Occurrences.Select(item =>
            item.End.Value.ToString("yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture)));
    }

    [Fact]
    public void WindowIncludesOverlapsAndComponentsThatDoNotRecur() {
        string content = Event("DTSTART:20260601T220000Z", "DURATION:PT4H", "RRULE:FREQ=DAILY") +
            Event("DTSTART:20260609T230000Z", "DTEND:20260610T000000Z") +
            Event("DTSTART:20260610T000000Z") +
            Event("DTSTART:20260611T000000Z") +
            Component("VTODO", "UID:due\r\nDUE:20260610T120000Z\r\n") +
            Component("VTODO", "UID:undated\r\n");

        IcsOccurrenceExpansionResult result = Expand(content, "20260610", "20260611");

        Assert.Equal("20260609T220000,20260610T000000,20260610T120000,20260610T220000", Starts(result));
        EmailDiagnostic undated = Assert.Single(result.Diagnostics);
        Assert.Equal("ICAL_OCCURRENCE_START_MISSING", undated.Code);
        Assert.Equal(OfficeDiagnosticSeverity.Information, undated.Severity);
        Assert.Equal("VCALENDAR[0]/VTODO[5]", undated.Location);
    }

    [Theory]
    [InlineData("FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=30")]
    [InlineData("FREQ=DAILY;BYMONTH=2;BYMONTHDAY=30;COUNT=5")]
    [InlineData("FREQ=SECONDLY;BYMONTH=2;BYMONTHDAY=30")]
    [InlineData("FREQ=SECONDLY;INTERVAL=2;BYSECOND=1")]
    [InlineData("FREQ=MONTHLY;BYDAY=MO;BYSETPOS=6")]
    [InlineData("FREQ=YEARLY;INTERVAL=2147483647")]
    [InlineData("FREQ=SECONDLY;INTERVAL=2147483647;BYMONTH=2;BYMONTHDAY=30")]
    public void RuleThatNeverMatchesStops(string rule) {
        IcsOccurrenceExpansionResult result = IcsDocument.Parse(Calendar(Event("DTSTART:20260101T000000Z", "RRULE:" + rule)))
            .ExpandOccurrences(DateTimeOffset.MinValue, DateTimeOffset.MaxValue);

        Assert.Equal("20260101T000000", Starts(result));
        Assert.InRange(result.CandidatesInspected, 0, 1000000);
        Assert.Equal(result.WasTruncated, result.Diagnostics.Any(item => item.Code == "ICAL_OCCURRENCE_CANDIDATE_LIMIT"));
    }

    [Fact]
    public void CandidateLimitEndsTheWorkAndKeepsPlainEvents() {
        string content = Event("DTSTART:20260101T000000Z", "RRULE:FREQ=SECONDLY;INTERVAL=2;BYSECOND=1") +
            Event("DTSTART:20260201T000000Z");

        IcsOccurrenceExpansionResult result = Expand(content, "20260101", "20270101",
            new IcsOccurrenceExpansionOptions { MaxCandidates = 500 });

        Assert.Equal("20260101T000000,20260201T000000", Starts(result));
        Assert.True(result.WasTruncated);
        EmailDiagnostic diagnostic = Assert.Single(result.Diagnostics);
        Assert.Equal("ICAL_OCCURRENCE_CANDIDATE_LIMIT", diagnostic.Code);
        Assert.Equal("VCALENDAR[0]/VEVENT[0]", diagnostic.Location);
        Assert.Equal(500, diagnostic.MaximumValue);
    }

    [Fact]
    public void OccurrenceLimitKeepsTheEarliestAcrossComponents() {
        string content = Event("DTSTART:20260101T120000Z", "RRULE:FREQ=DAILY") +
            Event("DTSTART:20260101T060000Z", "RRULE:FREQ=DAILY") +
            Event("DTSTART:20260102T000000Z");

        IcsOccurrenceExpansionResult result = Expand(content, "20260101", "99990101",
            new IcsOccurrenceExpansionOptions { MaxOccurrences = 4 });

        Assert.Equal("20260101T060000,20260101T120000,20260102T000000,20260102T060000", Starts(result));
        Assert.True(result.WasTruncated);
        Assert.Equal("ICAL_OCCURRENCE_LIMIT", Assert.Single(result.Diagnostics).Code);
        Assert.True(result.CandidatesInspected < 100);

        IcsOccurrenceExpansionResult exact = Expand(Event("DTSTART:20260101T120000Z", "RRULE:FREQ=DAILY;COUNT=4"),
            "20260101", "99990101", new IcsOccurrenceExpansionOptions { MaxOccurrences = 4 });
        Assert.False(exact.WasTruncated);
        Assert.Equal(4, exact.Occurrences.Count);
    }

    [Fact]
    public void DistantWindowOfAnUncountedSeriesIsReachedDirectly() {
        IcsOccurrenceExpansionResult result = Expand(NewYork + Event("DTSTART;TZID=America/New_York:19970902T090000",
            "RRULE:FREQ=SECONDLY;INTERVAL=7"), "20260701", "20260702", new IcsOccurrenceExpansionOptions { MaxOccurrences = 3 });

        // 909,532,800 seconds separate the start and the window; the next multiple of seven follows it.
        long elapsed = (long)(result.Occurrences[0].StartInstant - new DateTimeOffset(1997, 9, 2, 9, 0, 0, TimeSpan.FromHours(-4))).TotalSeconds;
        Assert.Equal(0, elapsed % 7);
        Assert.Equal(new DateTimeOffset(2026, 7, 1, 0, 0, 0, TimeSpan.Zero).Date, result.Occurrences[0].StartInstant.UtcDateTime.Date);
        Assert.InRange(result.Occurrences[0].StartInstant.UtcDateTime.TimeOfDay.TotalSeconds, 0, 6);
        Assert.Equal(3, result.Occurrences.Count);
    }

    [Fact]
    public void CancellationStopsTheExpansion() {
        IcsDocument document = IcsDocument.Parse(Calendar(Event("DTSTART:20260101T000000Z", "RRULE:FREQ=SECONDLY;INTERVAL=2;BYSECOND=1")));
        using var source = new CancellationTokenSource(TimeSpan.FromMilliseconds(50));

        Assert.ThrowsAny<OperationCanceledException>(() => document.ExpandOccurrences(DateTimeOffset.MinValue,
            DateTimeOffset.MaxValue, new IcsOccurrenceExpansionOptions { MaxCandidates = int.MaxValue }, source.Token));
    }

    [Theory]
    [InlineData("DTSTART:20260601T090000Z", "RRULE:FREQ=FORTNIGHTLY", "ICAL_RRULE_FREQUENCY_INVALID", 1)]
    [InlineData("DTSTART:20260601T090000Z", "RRULE:FREQ=DAILY;BYMONTH=13", "ICAL_RRULE_PART_VALUE_INVALID", 1)]
    [InlineData("DTSTART:20260601T090000Z", "RRULE:FREQ=WEEKLY;BYDAY=1MO", "ICAL_RRULE_PART_RELATION_INVALID", 1)]
    [InlineData("DTSTART:20260601T090000Z", "RRULE:RSCALE=CHINESE;FREQ=YEARLY", "ICAL_RRULE_PART_UNSUPPORTED", 1)]
    [InlineData("DTSTART:20260601T090000Z", "RRULE:COUNT=2", "ICAL_RRULE_INVALID", 1)]
    [InlineData("DTSTART;VALUE=DATE:20260601", "RRULE:FREQ=HOURLY", "ICAL_RRULE_FREQUENCY_INVALID", 1)]
    [InlineData("DTSTART;VALUE=DATE:20260601", "RRULE:FREQ=DAILY;COUNT=2;BYHOUR=9", "ICAL_RRULE_TIME_PART_IGNORED", 2)]
    [InlineData("DTSTART:20260601T090000Z", "RRULE:FREQ=DAILY;UNTIL=20260603", "ICAL_RRULE_UNTIL_TYPE_MISMATCH", 3)]
    [InlineData("DTSTART:20260601T090000Z", "RRULE:FREQ=DAILY;UNTIL=20260603T090000Z;COUNT=2", "ICAL_RRULE_COUNT_UNTIL_CONFLICT", 2)]
    [InlineData("DTSTART:20260601T090000Z", "RDATE;VALUE=DATE:20260602", "ICAL_RDATE_TYPE_MISMATCH", 1)]
    [InlineData("DTSTART:20260601T090000Z", "RDATE:20260602T090000Z,nonsense", "ICAL_TEMPORAL_VALUE_INVALID", 2)]
    [InlineData("DTSTART:20260601T090000Z", "RRULE:FREQ=DAILY;COUNT=3\r\nEXDATE;VALUE=DATE:20260602", "ICAL_EXDATE_TYPE_MISMATCH", 2)]
    [InlineData("DTSTART:20260601T090000Z", "EXRULE:FREQ=DAILY", "ICAL_EXRULE_UNSUPPORTED", 1)]
    [InlineData("DTSTART;TZID=Nowhere/Unknown:20260601T090000", "RRULE:FREQ=DAILY", "ICAL_TIMEZONE_UNRESOLVED", 0)]
    [InlineData("DTSTART:20260601", "RRULE:FREQ=DAILY", "ICAL_TEMPORAL_VALUE_INVALID", 0)]
    [InlineData("SUMMARY:No start", "RRULE:FREQ=DAILY", "ICAL_OCCURRENCE_START_MISSING", 0)]
    public void ReportsWhatCannotBeFollowed(string start, string property, string code, int occurrences) {
        IcsOccurrenceExpansionResult result = Expand(Event(start, property), "20260101", "20270101");

        Assert.Equal(code, Assert.Single(result.Diagnostics).Code);
        Assert.Equal(occurrences, result.Occurrences.Count);
    }

    [Fact]
    public void UnusableEmbeddedTimeZoneFallsBackToTheSystemZone() {
        const string broken = "BEGIN:VTIMEZONE\r\nTZID:America/New_York\r\nBEGIN:STANDARD\r\nDTSTART:20071104T020000\r\n" +
            "RRULE:FREQ=NEVER\r\nTZOFFSETFROM:-0400\r\nTZOFFSETTO:-0500\r\nEND:STANDARD\r\nEND:VTIMEZONE\r\n";

        IcsOccurrenceExpansionResult result = Expand(broken + Event("DTSTART;TZID=America/New_York:20260601T090000"),
            "20260101", "20270101");

        Assert.Equal("2026-06-01T09:00:00-04:00", Instant(Assert.Single(result.Occurrences)));
        Assert.Equal("ICAL_TIMEZONE_INVALID", Assert.Single(result.Diagnostics).Code);
    }

    [Fact]
    public void EmbeddedTimeZoneReportsInterpretedRulesAndCountsItsDates() {
        const string start = "BEGIN:VTIMEZONE\r\nTZID:Custom\r\nBEGIN:STANDARD\r\nDTSTART:20200101T000000\r\n" +
            "TZOFFSETFROM:+0100\r\nTZOFFSETTO:+0100\r\n";
        const string end = "\r\nEND:STANDARD\r\nEND:VTIMEZONE\r\n";
        string item = Event("DTSTART;TZID=Custom:20260601T090000");

        IcsOccurrenceExpansionResult interpreted = Expand(start + "RRULE:FREQ=YEARLY;X-NOTE=1" + end + item, "20260101", "20270101");
        Assert.Equal("2026-06-01T09:00:00+01:00", Instant(Assert.Single(interpreted.Occurrences)));
        EmailDiagnostic diagnostic = Assert.Single(interpreted.Diagnostics);
        Assert.Equal("ICAL_RRULE_PART_UNSUPPORTED", diagnostic.Code);
        Assert.Equal("VCALENDAR[0]/VTIMEZONE[0]", diagnostic.Location);

        // The invalid value after the limit is never reached, so reading stopped inside the list.
        string dates = "RDATE:" + string.Join(",", Enumerable.Repeat("20210101T000000", 50)) + ",invalid";
        IcsOccurrenceExpansionResult limited = Expand(start + dates + end + item, "20260101", "20270101",
            new IcsOccurrenceExpansionOptions { MaxCandidates = 20 });
        Assert.True(limited.WasTruncated);
        Assert.Empty(limited.Occurrences);
        Assert.Equal("ICAL_OCCURRENCE_CANDIDATE_LIMIT", Assert.Single(limited.Diagnostics).Code);
    }

    private static IcsOccurrenceExpansionResult Expand(string content, string from, string to,
        IcsOccurrenceExpansionOptions? options = null) => IcsDocument.Parse(Calendar(content))
        .ExpandOccurrences(Day(from), Day(to), options);

    private static DateTimeOffset Day(string value) => new DateTimeOffset(DateTime.ParseExact(value, "yyyyMMdd",
        CultureInfo.InvariantCulture), TimeSpan.Zero);

    private static string Calendar(string content) =>
        "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\n" + content + "END:VCALENDAR\r\n";

    private static string Event(params string[] lines) => Component("VEVENT", string.Join("\r\n", lines) + "\r\n");

    private static string Component(string name, string lines) =>
        "BEGIN:" + name + "\r\n" + lines + "END:" + name + "\r\n";

    private static string Starts(IcsOccurrenceExpansionResult result) => string.Join(",", result.Occurrences.Select(item =>
        item.Start.Value.ToString("yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture)));

    private static string Instant(IcsOccurrence occurrence) =>
        occurrence.StartInstant.ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);

    private static IEnumerable<string> ParseDates(string text) {
        foreach (string group in text.Split(';')) {
            string[] parts = group.Trim().Split(new[] { ' ', ':' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string item in parts[2].Split(',')) {
                int[] range = item.Split('-').Select(int.Parse).ToArray();
                for (int day = range[0]; day <= range[range.Length - 1]; day++)
                    yield return parts[0].Substring(0, 5) + parts[0].Substring(5).PadLeft(2, '0') + "-" +
                        day.ToString("00", CultureInfo.InvariantCulture) + "T09:00-0" + parts[1].Substring(1) + ":00";
            }
        }
    }
}
