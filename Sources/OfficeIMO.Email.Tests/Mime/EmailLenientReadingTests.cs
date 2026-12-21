using Xunit;

namespace OfficeIMO.Email.Tests;

/// <summary>Real mailers break the MIME and RFC 5322 rules. A load keeps everything that can still be read.</summary>
public sealed class EmailLenientReadingTests {
    [Theory]
    [InlineData("Mon, 02 Mar 2026 10:15:30 -0800 (PST)", "2026-03-02T10:15:30-08:00")]
    [InlineData("Mon, 02 Mar 2026 10:15:30 EST", "2026-03-02T10:15:30-05:00")]
    [InlineData("2 Mar 26 10:15 PDT", "2026-03-02T10:15:00-07:00")]
    [InlineData("Mon (a \\) (nested) note), 2 Mar\r\n 2026 10:15:30\r\n\t+0530", "2026-03-02T10:15:30+05:30")]
    [InlineData("Tue, 2 Mar 2026 10:15:30 +0000", "2026-03-02T10:15:30+00:00")]
    [InlineData("Fri, 2 Jul 99 10:15:30 UT", "1999-07-02T10:15:30+00:00")]
    [InlineData("Mon, 02 Mar 2026 10:15:30 GMT+0100", "2026-03-02T10:15:30+01:00")]
    [InlineData("2026-03-02T10:15:30+01:00", "2026-03-02T10:15:30+01:00")]
    public void ObsoleteAndCommentedDatesAreRead(string date, string expected) {
        using EmailDocument document = Load("Date: " + date + "\r\nSubject: Dated\r\n\r\nbody", out EmailLoadReport report);

        Assert.Equal(DateTimeOffset.Parse(expected, System.Globalization.CultureInfo.InvariantCulture), document.Date);
        Assert.Equal(DateTimeOffset.Parse(expected, System.Globalization.CultureInfo.InvariantCulture).Offset, document.Date!.Value.Offset);
        Assert.Empty(report.NativeDiagnostics);
    }

    [Fact]
    public void DateWithUnknownZoneIsReadAsUtcAndReported() {
        using EmailDocument document = Load("Date: Mon, 02 Mar 2026 10:15:30 XYZT\r\n\r\nbody", out EmailLoadReport report);

        Assert.Equal(new DateTimeOffset(2026, 3, 2, 10, 15, 30, TimeSpan.Zero), document.Date);
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_DATE_ZONE_UNKNOWN");
    }

    [Fact]
    public void UnreadableDateKeepsItsHeaderAcrossFormatsAndIsNeverInvented() {
        const string header = "Date: sometime last spring\r\n";
        using EmailDocument document = Load(header + "Subject: Undated\r\n\r\nbody", out EmailLoadReport report);
        Assert.Null(document.Date);
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_DATE_INVALID");
        Assert.Contains(header, Encoding.ASCII.GetString(document.ToBytes()), StringComparison.Ordinal);

        using EmailDocument msg = EmailDocument.Load(document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }));
        Assert.Null(msg.Date);
        Assert.Contains(header, Encoding.ASCII.GetString(msg.ToBytes(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report
        })), StringComparison.Ordinal);

        using EmailDocument cleared = Load("Date: Mon, 02 Mar 2026 10:15:30 +0000\r\n\r\nbody", out _);
        cleared.Date = null;
        Assert.DoesNotContain("Date:", Encoding.ASCII.GetString(cleared.ToBytes()), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("SGVsbG8gdGVhbSE=", "Hello team!")]
    [InlineData("SGVsbG8gdGVhbSwgZ29vZCBuZXdz", "Hello team, good news")]
    public void MailingListFooterAfterBase64BodyIsKeptAsText(string payload, string expected) {
        const string footer = "_______________________________________________\r\nExample mailing list\r\nlist@lists.example.test";
        using EmailDocument document = Load("Subject: List post\r\nContent-Type: text/plain; charset=utf-8\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\n" + payload + "\r\n" + footer + "\r\n", out EmailLoadReport report);

        Assert.StartsWith(expected, document.Body.Text, StringComparison.Ordinal);
        Assert.EndsWith(footer, document.Body.Text!.TrimEnd(), StringComparison.Ordinal);
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_BASE64_TRAILING_TEXT");
        Assert.False(report.HasErrors);
    }

    [Theory]
    [InlineData(EmailReadContentStorage.Memory)]
    [InlineData(EmailReadContentStorage.TemporaryFiles)]
    public void DamagedPartsStayAvailableAndTheRestOfTheMessageLoads(EmailReadContentStorage storage) {
        byte[] good = { 1, 2, 3, 4, 5 };
        string eml = "Subject: Mixed\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nReadable body\r\n" +
            Attachment("broken.bin", "base64", "not*base64*at*all") +
            // Some producers leave bits set that the padding makes unused.
            Attachment("bits.bin", "base64", "SGVsbG9=") +
            Attachment("footer.bin", "base64", Convert.ToBase64String(good) + "\r\n-- \r\nScanned by example.test") +
            Attachment("good.bin", "base64", Convert.ToBase64String(good)) +
            "--x--\r\n";

        using EmailDocument document = Load(eml, out EmailLoadReport report, storage);

        Assert.Equal("Readable body", document.Body.Text!.Trim());
        Assert.Equal(new[] { "broken.bin", "bits.bin", "footer.bin", "good.bin" }, document.Attachments.Select(item => item.FileName));
        Assert.Equal("not*base64*at*all", Encoding.ASCII.GetString(Read(document.Attachments[0])));
        Assert.Equal("Hello", Encoding.ASCII.GetString(Read(document.Attachments[1])));
        Assert.Equal(good, Read(document.Attachments[2]));
        Assert.Equal(good, Read(document.Attachments[3]));
        Assert.True(report.HasErrors);
        Assert.Equal("message/part[1]", Assert.Single(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_BASE64_INVALID").Location);
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_BASE64_TRAILING_TEXT" && item.Location == "message/part[3]");
    }

    [Theory]
    [InlineData(EmailReadContentStorage.Memory)]
    [InlineData(EmailReadContentStorage.TemporaryFiles)]
    public void SavingAnUndecodedAttachmentKeepsItsSourceOrReportsTheLoss(EmailReadContentStorage storage) {
        const string payload = "not*base64*at*all\r\n--=_OfficeIMO_mixed_\r\n";
        const string encoded = "Content-Transfer-Encoding: base64\r\n\r\n" + payload + "\r\n--";
        using EmailDocument document = Load("Subject: Damaged\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nbody\r\n" + Attachment("broken.bin", "base64", payload) + "--x--\r\n", out _, storage);

        Assert.Contains(encoded, Encoding.ASCII.GetString(document.ToBytes()), StringComparison.Ordinal);
        var mailbox = new EmailMailbox();
        mailbox.AddMessage(new EmailMailboxEntry(document));
        Assert.Contains(encoded.Replace("\r\n", "\n"),
            Encoding.ASCII.GetString(mailbox.ToBytes()).Replace("\r\n", "\n"), StringComparison.Ordinal);

        var msg = new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg };
        Assert.False(document.AnalyzeConversion(msg).CanWrite);
        msg.LossPolicy = OfficeLossPolicy.Report;
        EmailSaveReport report = document.Save(new MemoryStream(), msg);
        Assert.Equal("attachment/0/content", Assert.Single(report.NativeDiagnostics,
            item => item.Code == "EMAIL_ATTACHMENT_CONTENT_NOT_DECODED").Location);

        document.Attachments[0].Content = new byte[] { 1, 2, 3 };
        Assert.True(document.AnalyzeConversion(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }).CanWrite);
        using EmailDocument replaced = EmailDocument.Load(document.ToBytes());
        Assert.Equal(new byte[] { 1, 2, 3 }, Read(replaced.Attachments[0]));
    }

    [Theory]
    [InlineData("multipart/mixed; boundary=declared", "EMAIL_MIME_BOUNDARY_NOT_FOUND")]
    [InlineData("multipart/mixed", "EMAIL_MIME_BOUNDARY_MISSING")]
    public void MultipartWithoutUsableBoundaryKeepsItsTextAsTheBody(string contentType, string code) {
        using EmailDocument document = Load("Subject: Unsplit\r\nContent-Type: " + contentType + "\r\n\r\nStill readable\r\n",
            out EmailLoadReport report);

        Assert.Equal("Still readable", document.Body.Text!.Trim());
        Assert.Contains(report.NativeDiagnostics, item => item.Code == code);
    }

    [Fact]
    public void ArtifactsWithoutAReadableMessageStillThrow() {
        Assert.Throws<OfficeInvalidFileException>(() => EmailDocument.Load(Encoding.ASCII.GetBytes("no header here")));
        Assert.Throws<OfficeInvalidFileException>(() => EmailMailbox.Load(Encoding.ASCII.GetBytes("Subject: not a mailbox\n\nbody\n")));
        Assert.Throws<OfficeLimitExceededException>(() => EmailDocument.Load(Encoding.ASCII.GetBytes(
            "Content-Type: multipart/mixed; boundary=x\r\n\r\n" + Attachment("large.bin", "base64", "AAAAAAAAAAAA") + "--x--\r\n"),
            new EmailLoadOptions { MaxAttachmentBytes = 4 }));
    }

    [Fact]
    public void OneDamagedMessageDoesNotRejectTheMailbox() {
        const string mbox = "From a@example.test Mon Mar 02 10:00:00 2026\nSubject: First\n\none\n\n" +
            "From b@example.test Mon Mar 02 10:01:00 2026\nSubject: Damaged\nContent-Type: application/octet-stream; name=b.bin\n" +
            "Content-Transfer-Encoding: base64\n\n***\n\n" +
            "From c@example.test Mon Mar 02 10:02:00 2026\n>From c@example.test Mon Mar 02 09:00:00 2026\nSubject: Forwarded\n\nthree\n";
        EmailLoadReport? report = null;

        using EmailMailbox mailbox = EmailMailbox.Load(Encoding.ASCII.GetBytes(mbox), new EmailMailboxLoadOptions {
            OnReport = delivered => report = (EmailLoadReport)delivered
        });

        Assert.Equal(new[] { "First", "Damaged", "Forwarded" }, mailbox.Messages.Select(entry => entry.Document.Subject));
        Assert.Equal("three", mailbox.Messages[2].Document.Body.Text!.Trim());
        Assert.StartsWith("message[1]", Assert.Single(report!.NativeDiagnostics, item =>
            item.Severity == OfficeDiagnosticSeverity.Error).Location, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Subject: Invitation: Planning\r\n", "Invitation: Planning")]
    [InlineData("", "Planning")]
    public void CalendarSummaryOnlyFillsAMissingSubject(string subjectHeader, string expected) {
        using EmailDocument document = Load(subjectHeader + "Content-Type: multipart/alternative; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nPlease join\r\n" +
            "--x\r\nContent-Type: text/calendar; method=REQUEST\r\n\r\nBEGIN:VCALENDAR\r\nVERSION:2.0\r\nMETHOD:REQUEST\r\n" +
            "BEGIN:VEVENT\r\nUID:planning@example.test\r\nDTSTART:20260302T100000Z\r\nSUMMARY:Planning\r\nEND:VEVENT\r\n" +
            "END:VCALENDAR\r\n--x--\r\n", out _);

        Assert.Equal(expected, document.Subject);
        Assert.NotNull(document.Appointment);
    }

    [Theory]
    [InlineData("Doe, Jane <jane@example.test>, Bob <bob@example.test>", "Doe, Jane|jane@example.test;Bob|bob@example.test")]
    [InlineData("Jane Q. Doe <jane@example.test>; bob@example.test", "Jane Q. Doe|jane@example.test;|bob@example.test")]
    [InlineData("Jane <@relay.example.test,@hub.example.test:jane@example.test>", "Jane|jane@example.test")]
    [InlineData("jane @ example . test, (Bob) bob@example.test", "|jane@example.test;Bob|bob@example.test")]
    [InlineData("Jane <jane@example.test> Bob <bob@example.test>", "Jane|jane@example.test;Bob|bob@example.test")]
    [InlineData("\"Jane <jane@example.test>, Bob <bob@example.test>", "Jane|jane@example.test;Bob|bob@example.test")]
    [InlineData("Jane <jane@example.test, bob@example.test", "Jane|jane@example.test;|bob@example.test")]
    [InlineData("Jane Doe jane@example.test, <bob@example.test> Bob", "Jane Doe|jane@example.test;Bob|bob@example.test")]
    [InlineData("\"Team @ HQ\": jane@example.test, Bob <bob@example.test>;", "|jane@example.test;Bob|bob@example.test")]
    [InlineData("=?utf-8?Q?J=C3=A4ne_=3Cjane=40example=2Etest=3E?=", "J\u00e4ne|jane@example.test")]
    [InlineData("<<jane@example.test>>", "|jane@example.test")]
    public void MalformedAddressListsKeepEveryMailbox(string value, string expected) {
        using EmailDocument document = Load("To: " + value + "\r\n\r\nbody", out EmailLoadReport report);

        Assert.Equal(expected, string.Join(";", document.Recipients.Select(item => item.Address.DisplayName + "|" + item.Address.Address)));
        Assert.Empty(report.NativeDiagnostics);
    }

    [Theory]
    [InlineData("Alice <alice@example.test>, Bob <bob@example.test>")]
    [InlineData("Authors: Alice <alice@example.test>, Bob <bob@example.test>;")]
    public void SeveralAuthorsGiveTheFirstAsFromAndSurviveARewrite(string from) {
        using EmailDocument document = Load("From: " + from + "\r\nSubject: Joint\r\n\r\nbody", out _);

        Assert.Equal("alice@example.test", document.From?.Address);
        string rewritten = Encoding.ASCII.GetString(document.ToBytes(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains("From: " + from + "\r\n", rewritten, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(EmailReadContentStorage.Memory)]
    [InlineData(EmailReadContentStorage.TemporaryFiles)]
    public void UuencodedBodiesAndAttachmentsAreDecoded(EmailReadContentStorage storage) {
        // "Cat" is the published uuencode sample; the second payload spans a full 45-byte line.
        byte[] payload = Enumerable.Range(0, 50).Select(value => (byte)(value * 5)).ToArray();
        string eml = "Content-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\nContent-Transfer-Encoding: x-uuencode\r\n\r\n" +
            "begin 644 cat.txt\r\n#0V%T\r\n`\r\nend\r\n" +
            Attachment("data.bin", "X-UUENCODE", Uuencode(payload)) +
            Attachment("cut.bin", "x-uuencode", "begin 644 cut.bin\r\n#0V%T") + "--x--\r\n";

        using EmailDocument document = Load(eml, out EmailLoadReport report, storage);

        Assert.Equal("Cat", document.Body.Text);
        Assert.Equal(payload, Read(document.Attachments[0]));
        Assert.Equal(payload.Length, document.Attachments[0].Length);
        Assert.StartsWith("begin 644", Encoding.ASCII.GetString(Read(document.Attachments[1])), StringComparison.Ordinal);
        Assert.Equal("message/part[2]", Assert.Single(report.NativeDiagnostics,
            item => item.Code == "EMAIL_MIME_TRANSFER_ENCODING_UNKNOWN").Location);
        using EmailDocument rewritten = EmailDocument.Load(document.ToBytes());
        Assert.Equal(payload, Read(rewritten.Attachments[0]));
    }

    private static string Uuencode(byte[] data) {
        var output = new StringBuilder("begin 644 data.bin\r\n");
        for (int offset = 0; offset < data.Length; offset += 45) {
            int count = Math.Min(45, data.Length - offset);
            output.Append((char)(count + 32));
            for (int index = 0; index < count; index += 3) {
                int value = 0;
                for (int part = 0; part < 3; part++) value = value << 8 | (index + part < count ? data[offset + index + part] : 0);
                for (int shift = 18; shift >= 0; shift -= 6) output.Append((value >> shift & 63) == 0 ? '`' : (char)((value >> shift & 63) + 32));
            }
            output.Append("\r\n");
        }
        return output.Append("`\r\nend").ToString();
    }

    private static string Attachment(string name, string encoding, string payload) =>
        "--x\r\nContent-Type: application/octet-stream; name=" + name + "\r\nContent-Disposition: attachment; filename=" + name +
        "\r\nContent-Transfer-Encoding: " + encoding + "\r\n\r\n" + payload + "\r\n";

    private static byte[] Read(EmailAttachment attachment) {
        using Stream input = attachment.OpenContentStream();
        using var output = new MemoryStream();
        input.CopyTo(output);
        return output.ToArray();
    }

    private static EmailDocument Load(string eml, out EmailLoadReport report,
        EmailReadContentStorage storage = EmailReadContentStorage.Memory) {
        EmailLoadReport? delivered = null;
        EmailDocument document = EmailDocument.Load(new MemoryStream(Encoding.ASCII.GetBytes(eml)), new EmailLoadOptions {
            ContentStorage = storage,
            OnReport = value => delivered = (EmailLoadReport)value
        });
        report = delivered!;
        return document;
    }
}
