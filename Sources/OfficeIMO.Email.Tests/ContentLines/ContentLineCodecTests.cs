using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class ContentLineCodecTests {
    [Fact]
    public void LeadingUtf8BomIsIgnored() {
        byte[] payload = new UTF8Encoding(encoderShouldEmitUTF8Identifier: true).GetPreamble()
            .Concat(Encoding.UTF8.GetBytes(
                "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//BOM//EN\r\nEND:VCALENDAR\r\n"))
            .ToArray();

        IcsDocument document = IcsDocument.Load(payload);

        Assert.Single(document.Calendars);
        Assert.Equal("-//BOM//EN", document.Calendars[0].GetFirstProperty("PRODID")?.Value);
    }

    [Theory]
    [InlineData("iso-8859-1")]
    [InlineData("utf-16")]
    [InlineData("utf-16BE")]
    public void CardsOfOldPhonesAndOutlookOpenInTheirOwnEncoding(string encoding) {
        bool isLatin = encoding == "iso-8859-1";
        // The second name carries another CHARSET, so one encoding for the whole file is not enough.
        string card = "BEGIN:VCARD\r\nVERSION:2.1\r\nFN" + (isLatin ? ";CHARSET=ISO-8859-1" : "") + ":J\u00f6rg M\u00fcller\r\n" +
            (isLatin ? "NOTE;CHARSET=ISO-8859-2:\u00b1\r\n" : "NOTE:\u0105\r\n") + "END:VCARD\r\n";
        Encoding wire = Encoding.GetEncoding(encoding);

        VCardDocument document = VCardDocument.Load(wire.GetPreamble().Concat(wire.GetBytes(card)).ToArray());

        Assert.Equal("J\u00f6rg M\u00fcller", document.Cards[0].GetFirstProperty("FN")!.Value);
        Assert.Equal("\u0105", document.Cards[0].GetFirstProperty("NOTE")!.Value);
        Assert.Equal("J\u00f6rg M\u00fcller", VCardDocument.Load(document.ToBytes()).Cards[0].GetFirstProperty("FN")!.Value);
    }

    [Fact]
    public void ControlCharactersAreRemovedAndReported() {
        var reports = new List<OfficeConversionReport>();
        const string source = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:x\r\nBEGIN:VEVENT\r\n" +
            "UID:1\r\nDTSTAMP:20260101T000000Z\r\nDTSTART:20260102T000000Z\r\nSUMMARY:Plan\u0001ning\u0000\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n";
        IcsDocument calendar = IcsDocument.Load(Encoding.UTF8.GetBytes(source), new ContentLineLoadOptions { OnReport = reports.Add });
        const string card = "BEGIN:VCARD\r\nVERSION:3.0\r\nN:Kowalska;Anna\r\nFN:Anna\u0001 Kowalska\r\nEND:VCARD\r\n";
        foreach (string mail in new[] { "text/calendar\r\n\r\n" + source, "text/vcard\r\n\r\n" + card }) {
            EmailReadResult read = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes("MIME-Version: 1.0\r\nContent-Type: " + mail));
            Assert.Contains(read.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_CONTENT_LINE_CONTROL_CHARACTERS_REMOVED");
        }

        Assert.Equal("Planning", Assert.Single(calendar.ToEmails()).Subject);
        Assert.Contains(Assert.Single(reports).Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_CONTENT_LINE_CONTROL_CHARACTERS_REMOVED");
    }

    [Fact]
    public void CharactersTheEncodingCannotHoldAreReportedOrRefused() {
        VCardDocument card = VCardDocument.Parse("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Zażółć\r\nEND:VCARD\r\n");
        IcsDocument calendar = IcsDocument.Parse("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Zażółć//EN\r\nEND:VCALENDAR\r\n");
        var reports = new List<OfficeConversionReport>();
        var ascii = new ContentLineSaveOptions { Encoding = Encoding.ASCII, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add };

        Assert.Contains("FN:Za????", card.ToVCard(ascii));
        Assert.Contains("Za????", calendar.ToIcs(ascii));
        reports.Add(card.Save(new MemoryStream(), new ContentLineSaveOptions { Encoding = Encoding.ASCII, LossPolicy = OfficeLossPolicy.Report }));

        Assert.Equal(3, reports.Count);
        Assert.All(reports, report => Assert.True(report.HasLoss));
        Assert.Throws<OfficeConversionException>(() => card.ToBytes(new ContentLineSaveOptions { Encoding = Encoding.ASCII }));
    }

    [Fact]
    public void MalformedInputTokensAreReportedAsInvalidData() {
        Assert.Throws<InvalidDataException>(() => IcsDocument.Parse(
            "BEGIN:VCAL ENDAR\r\nVERSION:2.0\r\nEND:VCAL ENDAR\r\n", Strict));
        Assert.Throws<InvalidDataException>(() => VCardDocument.Parse(
            "BEGIN:VCARD\r\nVERSION:4.0\r\nBAD NAME:value\r\nEND:VCARD\r\n", Strict));
    }

    [Fact]
    public void ComponentDelimitersRejectParameters() {
        Assert.Throws<InvalidDataException>(() => IcsDocument.Parse(
            "BEGIN;X-PARAM=value:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\nEND:VCALENDAR\r\n", Strict));
        Assert.Throws<InvalidDataException>(() => VCardDocument.Parse(
            "BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Test\r\nEND;X-PARAM=value:VCARD\r\n", Strict));
    }

    [Fact]
    public void EntriesAfterAnUnfinishedEventStandBesideItAndItsAlarmStaysInIt() {
        using IcsDocument calendar = IcsDocument.Parse(string.Join("\r\n", "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Test//EN",
            "BEGIN:VEVENT", "UID:1", "BEGIN:VALARM", "ACTION:DISPLAY", "BEGIN:VTODO", "UID:2", "END:VTODO", "END:VCALENDAR"));

        Assert.Equal(new[] { "VEVENT", "VTODO" }, calendar.Calendars.Single().Components.Select(component => component.Name));
        Assert.Equal("VALARM", calendar.Calendars.Single().Components[0].Components.Single().Name);
    }

    [Theory]
    [InlineData("STANDARD", "DAYLIGHT")]
    [InlineData("DAYLIGHT", "STANDARD")]
    public void TheOtherTimeOfAZoneStandsBesideAnUnfinishedOne(string unfinished, string complete) {
        using IcsDocument calendar = IcsDocument.Parse(string.Join("\r\n", "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Test//EN", "BEGIN:VTIMEZONE", "TZID:Zone",
            "BEGIN:" + unfinished, "TZOFFSETTO:+0100", "BEGIN:" + complete, "TZOFFSETTO:+0200", "END:" + complete, "END:VTIMEZONE", "END:VCALENDAR"));

        Assert.Equal(new[] { unfinished, complete }, calendar.Calendars.Single().Components.Single().Components.Select(component => component.Name));
    }

    private static ContentLineLoadOptions Strict => new ContentLineLoadOptions { StrictParsing = true };

    [Fact]
    public void LinesThatDoNotFollowTheFormatAreReportedWithTheirPositionAndTheRestIsKept() {
        OfficeConversionReport? report = null;
        string[] lines = {
            "BEGIN:VCARD", "VERSION:3.0", "FN:First", " name", "no delimiter", "no delimiter either", "BAD NAME:value", "NOTE:Kept",
            // This card has no END, so the next one starts inside it.
            "BEGIN:VCARD", "VERSION:3.0", "FN:Third", "END:VCARD", "END:VEVENT", ";broken:value"
        };

        using VCardDocument cards = VCardDocument.Parse(string.Join("\r\n", lines), new ContentLineLoadOptions { OnReport = value => report = value });

        Assert.Equal(new[] { "Firstname", "Third" }, cards.Cards.Select(card => card.GetFirstProperty("FN")!.Value));
        Assert.Equal("Kept", cards.Cards[0].GetFirstProperty("NOTE")!.Value);
        Assert.Collection(report!.Diagnostics,
            found => AssertFound(found, "EMAIL_CONTENT_LINE_SKIPPED", "Lines 5 to 6 "),
            found => AssertFound(found, "EMAIL_CONTENT_LINE_SKIPPED", "Line 7 "),
            found => AssertFound(found, "EMAIL_CONTENT_LINE_SKIPPED", "Line 13 "),
            found => AssertFound(found, "EMAIL_CONTENT_LINE_SKIPPED", "Line 14 "),
            found => AssertFound(found, "EMAIL_CONTENT_LINE_COMPONENT_UNTERMINATED", "line 1 "));

        static void AssertFound(OfficeDiagnostic found, string code, string position) {
            Assert.Equal(code, found.Code);
            Assert.Contains(position, found.Message);
        }
    }

    [Fact]
    public void PublicContentLineApisRejectNonAsciiTokens() {
        Assert.Throws<ArgumentException>(() => new ContentLineComponent("VÉVENT"));
        Assert.Throws<ArgumentException>(() => new ContentLineProperty("NÅME", "value"));
        Assert.Throws<ArgumentException>(() => new ContentLineParameter("TYPÉ", "work"));

        var document = VCardDocument.Create();
        ContentLineProperty property = document.Cards.Single().AddProperty("EMAIL", "a@example.test");
        property.Group = "grøup";
        Assert.Throws<ArgumentException>(() => document.ToVCard());
    }

    [Fact]
    public void ManyShortPhysicalFoldsUnfoldWithinTheConfiguredLinearBound() {
        var source = new StringBuilder("BEGIN:VCARD\r\nVERSION:4.0\r\nFN:first");
        for (int index = 0; index < 100_000; index++) source.Append("\r\n x");
        source.Append("\r\nEND:VCARD\r\n");

        VCardDocument document = VCardDocument.Parse(source.ToString(),
            new ContentLineLoadOptions {
                MaxInputBytes = 1024 * 1024,
                MaxUnfoldedLineBytes = 256 * 1024
            });

        Assert.Equal(100_005, document.Cards[0].GetFirstProperty("FN")?.Value.Length);
    }

    [Fact]
    public void ManyQuotedHeaderFoldsWithColonsParseWithinTheConfiguredLinearBound() {
        var source = new StringBuilder("BEGIN:VCARD\r\nVERSION:4.0\r\nFN;X-NAME=\"start");
        for (int index = 0; index < 10_000; index++) source.Append("\r\n :part");
        source.Append("\r\n end\":display name\r\nEND:VCARD\r\n");

        ContentLineProperty formattedName = VCardDocument.Parse(source.ToString(),
            new ContentLineLoadOptions {
                MaxInputBytes = 256 * 1024,
                MaxUnfoldedLineBytes = 128 * 1024
            }).Cards.Single().GetFirstProperty("FN")!;

        Assert.Equal("display name", formattedName.Value);
        Assert.StartsWith("start:part", formattedName.GetParameter("X-NAME")!.Values.Single());
    }

    [Fact]
    public void ManyDeferredQuotedPrintableSoftBreaksCompactWithinTheConfiguredLinearBound() {
        var source = new StringBuilder(
            "BEGIN:VCARD\r\nVERSION:2.1\r\nFN;ENCODING=QUOTED-PRINTABLE:start");
        for (int index = 0; index < 25_000; index++) source.Append("=\r\n x");
        source.Append("display name\r\nEND:VCARD\r\n");

        ContentLineProperty formattedName = VCardDocument.Parse(source.ToString(),
            new ContentLineLoadOptions {
                MaxInputBytes = 256 * 1024,
                MaxUnfoldedLineBytes = 64 * 1024
            }).Cards.Single().GetFirstProperty("FN")!;

        Assert.Equal("start" + new string('x', 25_000) + "display name", formattedName.Value);
    }

    [Fact]
    public void QuotedPrintableUnfoldingPreservesEqualsMarkersInThePropertyHeader() {
        const string source = "BEGIN:VCARD\r\nVERSION:2.1\r\n" +
            "FN;ENCODING=QUOTED-PRINTABLE;X-NAME=\"a=\r\n b\":value\r\nEND:VCARD\r\n";

        ContentLineProperty formattedName = VCardDocument.Parse(source)
            .Cards.Single().GetFirstProperty("FN")!;

        Assert.Equal("a=b", formattedName.GetParameter("X-NAME")!.Values.Single());
        Assert.Equal("value", formattedName.Value);
    }

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    public void QuotedPrintableSoftBreakMarkerDoesNotCountAgainstTheUnfoldedLineLimit(
        string continuationPrefix) {
        const string prefix = "FN;ENCODING=QUOTED-PRINTABLE:";
        string value = new string('a', 64 - prefix.Length - 1);
        string source = "BEGIN:VCARD\r\nVERSION:2.1\r\n" + prefix + value +
            "=\r\n" + continuationPrefix + "b\r\nEND:VCARD\r\n";

        ContentLineProperty formattedName = VCardDocument.Parse(source,
            new ContentLineLoadOptions { MaxUnfoldedLineBytes = 64 })
            .Cards.Single().GetFirstProperty("FN")!;

        Assert.Equal(value + "b", formattedName.Value);
    }

    [Fact]
    public void EmptyPhysicalFoldsDoNotDuplicateDeferredSoftBreakOffsets() {
        const string source = "BEGIN:VCARD\r\nVERSION:2.1\r\n" +
            "FN;ENCODING=QUOTED-PRINTABLE:A=\r\n \r\n B=\r\n \r\n C\r\nEND:VCARD\r\n";

        ContentLineProperty formattedName = VCardDocument.Parse(source)
            .Cards.Single().GetFirstProperty("FN")!;

        Assert.Equal("ABC", formattedName.Value);
    }

    [Fact]
    public void Parameters_RoundTripRfc6868AndRepeatedValues() {
        const string source = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\n" +
            "BEGIN:VEVENT\r\nATTENDEE;CN=Dee^'Arcy^^Team^nLine;MEMBER=\"mailto:a@example.com\",\"mailto:b@example.com\":mailto:c@example.com\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n";

        IcsDocument document = IcsDocument.Parse(source);
        ContentLineProperty attendee = document.GetComponents("VEVENT").Single().GetFirstProperty("ATTENDEE")!;

        Assert.Equal("Dee\"Arcy^Team\nLine", attendee.GetParameter("CN")!.Values.Single());
        Assert.Equal(new[] { "mailto:a@example.com", "mailto:b@example.com" },
            attendee.GetParameter("MEMBER")!.Values);

        IcsDocument reparsed = IcsDocument.Parse(document.ToIcs());
        ContentLineProperty reparsedAttendee = reparsed.GetComponents("VEVENT").Single()
            .GetFirstProperty("ATTENDEE")!;
        Assert.Equal(attendee.GetParameter("CN")!.Values, reparsedAttendee.GetParameter("CN")!.Values);
        Assert.Equal(attendee.GetParameter("MEMBER")!.Values, reparsedAttendee.GetParameter("MEMBER")!.Values);
    }

    [Theory]
    [InlineData("\0")]
    [InlineData("\b")]
    [InlineData("\u001F")]
    [InlineData("\u007F")]
    public void WritersRejectProhibitedAsciiControlsInMutableParameterValues(string control) {
        var calendar = IcsDocument.Create();
        calendar.Calendars.Single().AddProperty("X-CONTROL", "value")
            .SetParameter("X-PARAM", "left" + control + "right");
        var contact = VCardDocument.Create();
        contact.Cards.Single().GetFirstProperty("VERSION")!.Value = "3.0";
        contact.Cards.Single().AddProperty("FN", "Control test")
            .SetParameter("X-PARAM", "left" + control + "right");

        Assert.Throws<InvalidDataException>(() => calendar.ToIcs());
        Assert.Throws<InvalidDataException>(() => contact.ToVCard());
    }

    [Fact]
    public void WritersAllowHorizontalTabsInMutableParameterValues() {
        var calendar = IcsDocument.Create();
        calendar.Calendars.Single().AddProperty("X-TAB", "value")
            .SetParameter("X-PARAM", "left\tright");
        var contact = VCardDocument.Create();
        contact.Cards.Single().GetFirstProperty("VERSION")!.Value = "3.0";
        contact.Cards.Single().AddProperty("FN", "Tab test")
            .SetParameter("X-PARAM", "left\tright");

        Assert.Contains("X-PARAM=left\tright", calendar.ToIcs(), StringComparison.Ordinal);
        Assert.Contains("X-PARAM=left\tright", contact.ToVCard(), StringComparison.Ordinal);
    }

    [Fact]
    public void Writer_FoldsUnicodeAtUtf8OctetBoundary() {
        var document = IcsDocument.Create();
        ContentLineComponent calendar = document.Calendars.Single();
        ContentLineComponent appointment = calendar.AddComponent("VEVENT");
        appointment.AddProperty("UID", "folding@example.com");
        appointment.AddProperty("SUMMARY", string.Concat(Enumerable.Repeat("Meeting 😀 zażółć ", 12)));

        string serialized = document.ToIcs();
        string[] physicalLines = serialized.Split(new[] { "\r\n" }, StringSplitOptions.RemoveEmptyEntries);

        Assert.Contains(physicalLines, line => line.StartsWith(" ", StringComparison.Ordinal));
        Assert.All(physicalLines, line => Assert.True(Encoding.UTF8.GetByteCount(line) <= 75, line));
        Assert.Equal(appointment.GetFirstProperty("SUMMARY")!.Value,
            IcsDocument.Parse(serialized).GetComponents("VEVENT").Single().GetFirstProperty("SUMMARY")!.Value);
    }

    [Fact]
    public void MessageCalendarFoldsUnicodeAtUtf8OctetBoundary() {
        // Characters of one to four octets in turn, so that a fold falls next to each kind.
        string subject = string.Concat(Enumerable.Repeat("aé€😀", 40));
        EmailDocument document = EmailDocument.Create().Subject(subject);
        var start = new DateTimeOffset(2026, 10, 1, 9, 0, 0, TimeSpan.Zero);
        document.Appointment = new OutlookAppointment { Start = start, End = start.AddHours(1) };

        string calendar = new UTF8Encoding(false, true).GetString(IcsCalendarCodec.Create(document));

        Assert.All(calendar.Split(new[] { "\r\n" }, StringSplitOptions.None),
            line => Assert.InRange(Encoding.UTF8.GetByteCount(line), 0, 75));
        Assert.Contains("SUMMARY:" + subject + "\r\n", calendar.Replace("\r\n ", string.Empty), StringComparison.Ordinal);
    }

    [Fact]
    public void Reader_RejectsConfiguredInputAndLineLimits() {
        const string source = "BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Long display name\r\nEND:VCARD\r\n";

        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => VCardDocument.Parse(source,
            new ContentLineLoadOptions { MaxInputBytes = 8 }));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => VCardDocument.Parse(source,
            new ContentLineLoadOptions { MaxUnfoldedLineBytes = 8 }));
    }

    [Fact]
    public void Writer_RejectsConfiguredOutputLimit() {
        var document = VCardDocument.Create();
        document.Cards.Single().AddProperty("FN", "A contact name");

        Assert.Throws<OfficeLimitExceededException>(() => document.ToBytes(
            new ContentLineSaveOptions { MaxOutputBytes = 16 }));
    }

    [Fact]
    public void ReaderRejectsNestingLimitsBeyondTheTraversableModelDepth() {
        const string calendar = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\nEND:VCALENDAR\r\n";

        Assert.NotNull(IcsDocument.Parse(calendar, new ContentLineLoadOptions { MaxNestingDepth = 256 }));
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            IcsDocument.Parse(calendar, new ContentLineLoadOptions { MaxNestingDepth = 257 }));
    }

    [Fact]
    public void LegacyQuotedParameterEscapesDoNotSplitEmbeddedCommaOrQuote() {
        const string source = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\n" +
            "BEGIN:VEVENT\r\nATTENDEE;CN=\"Doe, \\\"John\\\"\";X-PATH=\"C:\\Temp\":mailto:john@example.com\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n";

        ContentLineProperty attendee = IcsDocument.Parse(source).GetComponents("VEVENT")
            .Single().GetFirstProperty("ATTENDEE")!;

        Assert.Equal("Doe, \"John\"", attendee.GetParameter("CN")!.Values.Single());
        Assert.Equal("C:\\Temp", attendee.GetParameter("X-PATH")!.Values.Single());
        Assert.Equal("mailto:john@example.com", attendee.Value);

        ContentLineProperty reparsed = IcsDocument.Parse(IcsDocument.Parse(source).ToIcs())
            .GetComponents("VEVENT").Single().GetFirstProperty("ATTENDEE")!;
        Assert.Equal("C:\\Temp", reparsed.GetParameter("X-PATH")!.Values.Single());
    }

    [Theory]
    [InlineData("CN=\"Doe\\\", John\"", "Doe\", John")]
    [InlineData("CN=\"Doe\\\"; John\"", "Doe\"; John")]
    [InlineData("CN=\"key\\\": value\"", "key\": value")]
    public void LegacyEscapedQuotesBeforeDelimitersRemainInsideTheParameter(
        string parameter, string expected) {
        string source = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\n" +
            "BEGIN:VEVENT\r\nATTENDEE;" + parameter + ":mailto:a@example.com\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n";

        ContentLineProperty attendee = IcsDocument.Parse(source).GetComponents("VEVENT")
            .Single().GetFirstProperty("ATTENDEE")!;

        Assert.Equal(expected, attendee.GetParameter("CN")!.Values.Single());
        Assert.Equal("mailto:a@example.com", attendee.Value);
    }

    [Fact]
    public void QuotedRfcParametersPreserveLiteralAndTrailingBackslashes() {
        const string source = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\n" +
            "BEGIN:VEVENT\r\nATTENDEE;X-DOUBLE=\"C:\\\\Temp\";X-TRAIL=\"C:\\\":mailto:a@example.com\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n";

        ContentLineProperty attendee = IcsDocument.Parse(source).GetComponents("VEVENT")
            .Single().GetFirstProperty("ATTENDEE")!;

        Assert.Equal("C:\\\\Temp", attendee.GetParameter("X-DOUBLE")!.Values.Single());
        Assert.Equal("C:\\", attendee.GetParameter("X-TRAIL")!.Values.Single());
        ContentLineProperty reparsed = IcsDocument.Parse(IcsDocument.Parse(source).ToIcs())
            .GetComponents("VEVENT").Single().GetFirstProperty("ATTENDEE")!;
        Assert.Equal(attendee.GetParameter("X-DOUBLE")!.Values,
            reparsed.GetParameter("X-DOUBLE")!.Values);
        Assert.Equal(attendee.GetParameter("X-TRAIL")!.Values,
            reparsed.GetParameter("X-TRAIL")!.Values);
    }

    [Fact]
    public void WriterCountsContinuationSpaceInConfiguredEncoding() {
        var document = VCardDocument.Create();
        document.Cards.Single().AddProperty("FN", "abcdefghijklmnop");
        var encoding = new UnicodeEncoding(bigEndian: false, byteOrderMark: false);
        var options = new ContentLineSaveOptions { FoldAtOctets = 12, Encoding = encoding };

        string serialized = encoding.GetString(document.ToBytes(options));
        string[] lines = serialized.Split(new[] { "\r\n" }, StringSplitOptions.RemoveEmptyEntries);

        Assert.Contains(lines, line => line.StartsWith(" ", StringComparison.Ordinal));
        Assert.All(lines, line => Assert.True(encoding.GetByteCount(line) <= 12, line));
    }

    [Fact]
    public void WriterRejectsAFoldLimitThatCannotFitAUnicodeContinuation() {
        var document = VCardDocument.Create();
        document.Cards.Single().AddProperty("FN", "😀");

        Assert.Throws<InvalidDataException>(() => document.ToVCard(
            new ContentLineSaveOptions { FoldAtOctets = 4 }));
    }
}
