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
    [InlineData("Mon, 02 Mar 2026 10:15:30 +02", "2026-03-02T10:15:30+02:00")]
    [InlineData("Mon, 02 Mar 2026 10:15:30 -2:30", "2026-03-02T10:15:30-02:30")]
    [InlineData("2026-03-02T10:15:30+01:00", "2026-03-02T10:15:30+01:00")]
    [InlineData("Mon, 02 Mar 2026 10:15:30 0800", "2026-03-02T10:15:30+08:00")]
    [InlineData("Mon, 02 Mar 0026 10:15:30 -0800 (PST)", "2026-03-02T10:15:30-08:00")]
    [InlineData("Mon, 02 Mar 2026 10:15:30 JST", "2026-03-02T10:15:30+09:00")]
    [InlineData("Thu, 02 Jul 2026 10:15:30 CEST", "2026-07-02T10:15:30+02:00")]
    [InlineData("Thu, 02 Jul 2026 10:15:30 MET DST", "2026-07-02T10:15:30+02:00")]
    public void ObsoleteAndCommentedDatesAreRead(string date, string expected) {
        using EmailDocument document = Load("Date: " + date + "\r\nSubject: Dated\r\n\r\nbody", out EmailLoadReport report);

        Assert.Equal(DateTimeOffset.Parse(expected, System.Globalization.CultureInfo.InvariantCulture), document.Date);
        Assert.Equal(DateTimeOffset.Parse(expected, System.Globalization.CultureInfo.InvariantCulture).Offset, document.Date!.Value.Offset);
        Assert.Empty(report.NativeDiagnostics);
    }

    [Theory]
    [InlineData("XYZT")]
    // India, Israel and Ireland use this name.
    [InlineData("IST")]
    public void DateWithUnknownZoneIsReadAsUtcAndReported(string zone) {
        using EmailDocument document = Load("Date: Mon, 02 Mar 2026 10:15:30 " + zone + "\r\n\r\nbody", out EmailLoadReport report);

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
        string eml = "Subject: List post\r\nContent-Type: text/plain; charset=utf-8\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\n" + payload + "\r\n" + footer + "\r\n";
        using EmailDocument document = Load(eml, out EmailLoadReport report);

        Assert.StartsWith(expected, document.Body.Text, StringComparison.Ordinal);
        Assert.EndsWith(footer, document.Body.Text!.TrimEnd(), StringComparison.Ordinal);
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_BASE64_TRAILING_TEXT");
        Assert.False(report.HasErrors);

        // The retained text includes the line break that separates the footer from the decoded body.
        int length = document.Body.Text!.Length;
        Assert.Throws<OfficeLimitExceededException>(() => EmailDocument.Load(Encoding.ASCII.GetBytes(eml),
            new EmailLoadOptions { MaxDecodedPropertyBytes = length - 1 }));
    }

    private const string OpenMixed = "Content-Type: multipart/mixed; boundary=x\r\n\r\n--x\r\n";
    private const string AttachmentTail = "Content-Transfer-Encoding: base64\r\n\r\nSGVsbG8=\r\n--x--\r\n";

    [Theory]
    // A name does not make the only text of a message, or one form of it, an attachment.
    [InlineData("Content-Type: text/html; name=mail.html\r\n\r\n<b>H</b>", "html=<b>H</b>")]
    [InlineData("Content-Type: text/plain\r\nContent-Disposition: attachment; filename=a.txt\r\n\r\nT", "a.txt=T")]
    [InlineData("Content-Type: multipart/alternative; boundary=x; name=mail\r\n\r\n--x\r\nContent-Type: text/plain; name=a.txt\r\n\r\nT\r\n" +
        "--x\r\nContent-Type: text/html\r\nContent-Disposition: inline; filename=a.html\r\n\r\n<b>H</b>\r\n--x--\r\n", "text=T|html=<b>H</b>")]
    [InlineData("Content-Type: multipart/signed; boundary=y\r\n\r\n--y\r\nContent-Type: text/plain; name=a.txt\r\n\r\nT\r\n--y--\r\n", "text=T")]
    [InlineData(OpenMixed + "Content-Type: text/plain\r\n\r\nT\r\n--x\r\nContent-Type: text/plain; name=a.txt\r\n\r\nA\r\n--x--\r\n", "text=T|a.txt=A")]
    // Line endings that a gateway mixed, or that were converted twice.
    [InlineData("Subject: Mixed\n\r\nT", "subject=Mixed|text=T")]
    [InlineData(OpenMixed + "Content-Type: application/pdf; name=a.pdf\r\nContent-Transfer-Encoding: base64\n\r\nSGVsbG8=\r\n--x--\r\n", "a.pdf=Hello")]
    [InlineData("Subject: Doubled\r\r\n folded\r\r\n\r\r\none\r\r\ntwo\r\r\n", "subject=Doubled folded|text=one\r\ntwo\r\n")]
    [InlineData("Subject: Q\r\r\nContent-Transfer-Encoding: quoted-printable\r\r\n\r\r\na=0D=0D=0Ab=\r\r\nc\r\r\nd=0D", "subject=Q|text=a\r\r\nbc\r\nd\r")]
    // Comments are allowed between tokens. Missing separators, quoted types and unclosed quotes are not, but their meaning is clear.
    [InlineData("Content-Type: (a) text / html (b); charset=(c) iso-8859-2\r\n\r\n\u00b1", "html=\u0105")]
    [InlineData("Content-Type: \"text/html\" charset='iso-8859-2'\r\n\r\n\u00b1", "html=\u0105")]
    [InlineData("Content-Type: text; charset=iso-8859-2(c)\r\n\r\n\u00b1", "text=\u0105")]
    [InlineData("Content-Type: multipart/mixed, boundary=\"x\r\n\r\n--x\r\n\r\nT\r\n--x--\r\n", "text=T")]
    [InlineData(OpenMixed + "Content-Type: application/pdf\r\nContent-Disposition: attachment filename=\"a \"b\" c.pdf\"; size=5\r\n" + AttachmentTail, "a \"b\" c.pdf=Hello")]
    [InlineData(OpenMixed + "Content-Type: application/pdf; name=report (1), final.pdf\r\n" + AttachmentTail, "report (1), final.pdf=Hello")]
    [InlineData(OpenMixed + "Content-Type: application/pdf; name=\"=?utf-8?Q?a=22;_b.pdf?=\"\r\n" + AttachmentTail, "a\"; b.pdf=Hello")]
    [InlineData("Content-Transfer-Encoding: \"base-64\"; x\r\n\r\nSGVsbG8=", "text=Hello")]
    [InlineData("Content-Transfer-Encoding: (note) quoted-printable\r\n\r\na=20b= \r\nc=", "text=a bc")]
    // RFC 2045 section 6.8 asks decoders to ignore other characters.
    [InlineData("Content-Transfer-Encoding: base64\r\n\r\nSGVs!bG8gd29ybGQ=", "text=Hello world")]
    [InlineData("Content-Transfer-Encoding: base64\r\n\r\nSGVsbG8=\r\nd29ybGQ=", "text=Helloworld")]
    [InlineData("Content-Transfer-Encoding: base64\r\n\r\nSGVsbA=", "text=Hell")]
    [InlineData(OpenMixed + "Content-Type: application/pdf; name=a.pdf\r\nContent-Transfer-Encoding: base64\r\n\r\nSGVs!bG8gd29ybGQ=\r\n--x--\r\n", "a.pdf=Hello world")]
    // Text that names no usable charset, or names it in another place.
    [InlineData("Content-Type: text/html\r\n\r\n<meta http-equiv=Content-Type content='text/html; charset=windows-1251'>\u00cf", "html=<meta http-equiv=Content-Type content='text/html; charset=windows-1251'>\u041f")]
    [InlineData("Content-Type: text/html\r\n\r\n<meta charset=windows-1251>\u00c4\u0085", "html=<meta charset=windows-1251>\u0105")]
    [InlineData("Content-Type: text/plain; charset=cp-1250\r\n\r\n\u00b9", "text=\u0105")]
    [InlineData("Content-Type: text/plain; charset=iso8859-11\r\n\r\n\u00a1", "text=\u0e01")]
    [InlineData("Content-Type: text/plain; charset=x-nonexistent\r\n\r\ncaf\u00e9", "text=caf\u00e9")]
    [InlineData("Content-Type: text/plain; charset=unknown-8bit\r\n\r\n\u00c4\u0085", "text=\u0105")]
    [InlineData("Content-Type: text/plain; charset=utf-16\r\nContent-Transfer-Encoding: base64\r\n\r\n/v8AQQEF", "text=A\u0105")]
    [InlineData("Content-Type: text/html\r\n\r\n<!-- <meta charset=koi8-r> --><p title='<meta charset=koi8-r>'><meta name=note content='charset=koi8-r'>caf\u00e9",
        "html=<!-- <meta charset=koi8-r> --><p title='<meta charset=koi8-r>'><meta name=note content='charset=koi8-r'>caf\u00e9")]
    // Raw 8-bit text is decoded for each field, so one field does not damage another.
    [InlineData("Subject: Zo\u00c3\u00ab\r\nComments: caf\u00e9\r\n\r\nT", "subject=Zo\u00eb|comments=caf\u00e9|text=T")]
    [InlineData("Subject: caf\u00e9\r\n\r\nT", "subject=caf\u00e9|text=T")]
    [InlineData("Content-Type: multipart/mixed; boundary=x\r\n\r\n--x\r\nContent-Type: text/plain; charset=iso-8859-2\r\n\r\nT\r\n" +
        "--x\r\nContent-Type: application/pdf; name=\"\u00b1.pdf\"\r\n" + AttachmentTail, "text=T|\u0105.pdf=Hello")]
    // One message saved with its mailbox separator, and the space that RFC 822 allowed before a colon.
    [InlineData("From a@example.test Mon Mar  2 10:00:00 2026\r\nSubject: One\r\n\r\nT\r\n\r\nFrom here on", "subject=One|text=T\r\n\r\nFrom here on")]
    [InlineData("From a@example.test Mon Mar  2 10:00:00 2026\r\nSubject: One\r\n\r\nT\r\n\r\nFrom 10:00 on 3 March 2026 we are closed.\r\n" +
        "From b@example.test:\r\nNote: moved\r\n", "subject=One|text=T\r\n\r\nFrom 10:00 on 3 March 2026 we are closed.\r\nFrom b@example.test:\r\nNote: moved\r\n")]
    [InlineData("From : a@example.test\r\nSubject : One\r\n\r\nT", "subject=One|text=T")]
    [InlineData("To: ann.lee\u00a0@example.test, bo@example.test\r\n\r\nT", "to=ann.lee\u00a0@example.test|to=bo@example.test|text=T")]
    [InlineData("Message-ID: <one@\r\n example.test>\r\n\r\nT", "id=one@example.test|text=T")]
    [InlineData("Message-ID: <\"a \\\" b\" @example.test>\r\n\r\nT", "id=\"a \\\" b\"@example.test|text=T")]
    [InlineData("Message-ID: <one\u00c2\u00a0two@ example.test>\r\n\r\nT", "id=one\u00a0two@example.test|text=T")]
    // Browsers read this label as Windows-1252, which has printable characters where ISO-8859-1 has controls.
    [InlineData("Content-Type: text/plain; charset=iso-8859-1\r\n\r\n\u0080 5 \u0096 7 \u0093x\u0094", "text=\u20ac 5 \u2013 7 \u201cx\u201d")]
    [InlineData("To: Anna Example <anna@example.test> trailing\r\n\r\nT", "to=anna@example.test|text=T")]
    // Nothing separates the headers from the body.
    [InlineData("Subject: One\r\nSee you at 10:00.\r\nNote: moved", "subject=One|text=See you at 10:00.\r\nNote: moved")]
    [InlineData(OpenMixed + "Content-Type: application/pdf; name=a.pdf\r\nContent-Transfer-Encoding: base64\r\nSGVsbG8=\r\n--x--\r\n", "a.pdf=Hello")]
    [InlineData(OpenMixed + "Just text\r\n--x--\r\n", "text=Just text")]
    // The type names the root when an image comes first.
    [InlineData("Content-Type: multipart/related; type=\"text/html\"; boundary=x\r\n\r\n--x\r\nContent-Type: image/png; name=a.png\r\n\r\nI\r\n" +
        "--x\r\nContent-Type: text/html\r\n\r\n<b>H</b>\r\n--x--\r\n", "html=<b>H</b>|a.png=I")]
    public void SlightlyWrongMessagesAreReadInFull(string eml, string expected) {
        byte[] source = eml.Select(character => (byte)character).ToArray();
        var ambiguous = new List<string>();
        foreach (EmailReadContentStorage storage in new[] { EmailReadContentStorage.Memory, EmailReadContentStorage.TemporaryFiles }) {
            using EmailDocument document = EmailDocument.Load(new MemoryStream(source), new EmailLoadOptions { ContentStorage = storage });
            var content = new List<string>();
            if (document.Subject != null) content.Add("subject=" + document.Subject);
            if (document.MessageId != null) content.Add("id=" + document.MessageId);
            content.AddRange(document.Recipients.Select(recipient => "to=" + recipient.Address.Address));
            content.AddRange(document.Headers.Where(header => header.Name == "Comments").Select(header => "comments=" + header.Value));
            if (!string.IsNullOrEmpty(document.Body.Text)) content.Add("text=" + document.Body.Text);
            if (document.Body.Html != null) content.Add("html=" + document.Body.Html);
            content.AddRange(document.Attachments.Select(item => item.FileName + "=" + Encoding.ASCII.GetString(Read(item))));

            Assert.Equal(expected, string.Join("|", content));
            ambiguous.Add(string.Join("|", document.Attachments.Select(item => item.MimeDecodingWasAmbiguous)));
        }
        Assert.Equal(ambiguous[0], ambiguous[1]);
    }

    [Theory]
    [InlineData("text/plain; name=\"a \\\"b\\\" c.txt\"; charset=\"utf-8\" (note)", false)]
    [InlineData("text/plain; name=\"a \"b\" c.txt\"", true)]
    [InlineData("text/plain; name=a b.txt", true)]
    [InlineData("text/plain; charset='utf-8'", true)]
    [InlineData("text/plain; charset=utf-8, format=flowed", true)]
    public void ARepairedFieldIsReported(string contentType, bool reported) {
        using EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes("Content-Type: " + contentType + "\r\n\r\nT"));

        Assert.Equal(reported, result.Diagnostics.Any(item => item.Code == MimeValueParser.SyntaxRecoveredDiagnosticCode));
    }

    [Theory]
    [Trait("Category", "Performance")]
    [InlineData("(", "\"", "")]
    [InlineData("a", "\"(", ")")]
    [InlineData("a", "\",(", ")")]
    public void ManyCommentsAndQuotesDoNotStallTheReader(string type, string open, string close) {
        string Repeat(string text) => string.Concat(Enumerable.Repeat(text, 300_000));
        string value = "text/plain; " + Repeat(type) + "; name=\"" + Repeat(open) + Repeat(close);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        MimeValueParser.Parse(value, "text/plain", new List<EmailDiagnostic>(), "part");

        // The work must grow with the length, not with its square, which would take minutes.
        Assert.InRange(watch.Elapsed.TotalSeconds, 0, 20);
    }

    [Fact]
    [Trait("Category", "Performance")]
    public void ManySpacesInAnAddressDoNotStallTheReader() {
        string value = "a" + new string('\u00a0', 1_000_000) + "@example.test";
        var watch = System.Diagnostics.Stopwatch.StartNew();
        Assert.Single(MimeAddressParser.ParseMany(value));

        // The work must grow with the length, not with its square.
        Assert.InRange(watch.Elapsed.TotalSeconds, 0, 10);
    }

    [Theory]
    // The first line that is not a field starts the body, however long the text is.
    [InlineData("Subject: One\r\n", "body\r\n", 60, "", true)]
    [InlineData("Subject: One\r\n", "body\r\n", 60, "\r\nlast", true)]
    [InlineData("Subject: One\r\n", "SGVsbG8", 60, "", true)]
    // The headers take all 100 bytes, so the body starts right at the limit.
    [InlineData("Subject: One\r\nX-Note: 1234567890123456789012345678901234567890123456789012345678901234567890123456\r\n", "body\r\n", 60, "", true)]
    // These lines are fields, also where the limit cuts one, so the headers are too long.
    [InlineData("Subject: One\r\n", "Note: a\r\n", 60, "", false)]
    [InlineData("Subject: One\r\n", "LongName", 60, ": a\r\n\r\nbody", false)]
    public void ALongBodyWithoutABlankLineIsFoundInsideTheHeaderLimit(string headers, string text, int count, string end, bool isBody) {
        byte[] source = Encoding.ASCII.GetBytes(headers + string.Concat(Enumerable.Repeat(text, count)) + end);
        foreach (EmailReadContentStorage storage in new[] { EmailReadContentStorage.Memory, EmailReadContentStorage.TemporaryFiles }) {
            var options = new EmailLoadOptions { ContentStorage = storage, MaxHeaderBytes = 100 };
            if (isBody) {
                using EmailDocument document = EmailDocument.Load(new MemoryStream(source), options);
                Assert.Equal("One", document.Subject);
                Assert.Equal(source.Length - headers.Length, document.Body.Text!.Length);
            } else {
                Assert.Throws<OfficeLimitExceededException>(() => EmailDocument.Load(new MemoryStream(source), options));
            }
        }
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

    [Fact]
    public void CancellationStopsTheSearchForTheEndOfALongLine() {
        using var cancellation = new CancellationTokenSource();
        byte[] headers = Encoding.ASCII.GetBytes("Subject: One\r\n");
        int reads = 0;
        // The line after the subject never ends, and the limit falls inside it.
        int Read(byte[] buffer, int offset, int count) {
            Assert.False(cancellation.IsCancellationRequested);
            if (reads++ == 0) {
                headers.CopyTo(buffer, offset);
                return headers.Length;
            }
            for (int index = 0; index < count; index++) buffer[offset + index] = (byte)'a';
            if (reads == 5) cancellation.Cancel();
            return count;
        }

        Assert.Throws<OperationCanceledException>(() =>
            MimeHeaderParser.CaptureBlock(Read, 100, cancellation.Token, out _, hasBody: true));
        Assert.Equal(5, reads);
    }

    [Theory]
    [InlineData(EmailReadContentStorage.Memory)]
    [InlineData(EmailReadContentStorage.TemporaryFiles)]
    public void FewWordsInsideALongBase64PayloadAreIgnored(EmailReadContentStorage storage) {
        byte[] sent = Enumerable.Range(0, 3000).Select(value => (byte)(value * 7)).ToArray();
        string encoded = Convert.ToBase64String(sent, Base64FormattingOptions.InsertLineBreaks);
        // 24 letters, so what follows them still decodes to what was sent.
        string damaged = encoded.Insert(encoded.IndexOf('\n') + 1, "Seen: by averylongmailhosts\r\n");
        using EmailDocument document = Load("Content-Type: multipart/mixed; boundary=x\r\n\r\n" +
            Attachment("a.bin", "base64", damaged) + "--x--\r\n", out EmailLoadReport report, storage);

        Assert.Equal(sent.Skip(57), Read(document.Attachments[0]).Skip(57 + 18));
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_BASE64_CHARACTERS_IGNORED");
        Assert.True(document.Attachments[0].MimeDecodingWasAmbiguous);
    }

    [Theory]
    [InlineData("QUJD\r\nRE VG\r\n-- \r\nScanned by example.test", EmailReadContentStorage.Memory)]
    [InlineData("QUJD\r\nRE VG\r\n-- \r\nScanned by example.test", EmailReadContentStorage.TemporaryFiles)]
    [InlineData("QQ==\r\n\0\u007f", EmailReadContentStorage.Memory)]
    [InlineData("QQ==\r\n\0\u007f", EmailReadContentStorage.TemporaryFiles)]
    public void Base64FollowedByPossibleDataIsNotCutOff(string payload, EmailReadContentStorage storage) {
        using EmailDocument document = Load("Content-Type: multipart/mixed; boundary=x\r\n\r\n" +
            Attachment("broken.bin", "base64", payload) + "--x--\r\n", out EmailLoadReport report, storage);

        Assert.Equal(payload, Encoding.ASCII.GetString(Read(document.Attachments[0])));
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_BASE64_INVALID");
    }

    [Theory]
    [InlineData("***", false, EmailReadContentStorage.Memory)]
    [InlineData("***", false, EmailReadContentStorage.TemporaryFiles)]
    [InlineData("Subject: Inner\r\n\r\n--=_OfficeIMO_mixed_\r\n", true, EmailReadContentStorage.Memory)]
    // Regenerating these messages would lose something. Writing them back as they were sent does not.
    [InlineData("DKIM-Signature: v=1; d=example.test\r\nSubject: Inner\r\n\r\nbody", false, EmailReadContentStorage.Memory)]
    [InlineData("Content-Type: multipart/alternative; boundary=y\r\n\r\n--y\r\nContent-Type: text/plain\r\n\r\none\r\n" +
        "--y\r\nContent-Type: text/plain\r\n\r\ntwo\r\n--y--", false, EmailReadContentStorage.Memory)]
    public void SavingAnUndecodedAttachedMessageKeepsItsSourceUntilItIsEdited(string payload, bool canRegenerate,
        EmailReadContentStorage storage) {
        string encoded = "Content-Transfer-Encoding: base64\r\n\r\n" + payload + "\r\n--";
        using EmailDocument document = Load("Subject: Outer\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nbody\r\n" +
            Attachment("inner.eml", "base64", payload).Replace("application/octet-stream", "message/rfc822") + "--x--\r\n", out _, storage);
        document.Subject = "Changed";

        Assert.Contains(encoded, Encoding.ASCII.GetString(document.ToBytes()), StringComparison.Ordinal);

        document.Attachments[0].EmbeddedDocument!.Subject = "Edited";
        string edited = Encoding.ASCII.GetString(document.ToBytes(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report,
            SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
        }));
        Assert.Contains("Subject: Edited", edited, StringComparison.Ordinal);
        Assert.Equal(canRegenerate, document.AnalyzeConversion(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Fail }).CanWrite);

        document.Attachments[0].EmbeddedDocument = new EmailDocument { Subject = "Replaced" };
        Assert.Contains("Subject: Replaced", Encoding.ASCII.GetString(document.ToBytes()), StringComparison.Ordinal);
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
    [InlineData("plain", "", EmailReadContentStorage.Memory)]
    [InlineData("html", "", EmailReadContentStorage.TemporaryFiles)]
    [InlineData("plain", "mixed", EmailReadContentStorage.TemporaryFiles)]
    [InlineData("html", "alternative", EmailReadContentStorage.Memory)]
    [InlineData("html", "related", EmailReadContentStorage.Memory)]
    [InlineData("rtf", "mixed", EmailReadContentStorage.Memory)]
    [InlineData("plain", "message", EmailReadContentStorage.Memory)]
    [InlineData("html", "message", EmailReadContentStorage.TemporaryFiles)]
    public void SavingAnUndecodedBodyKeepsItsSourceOrReportsTheLossUntilItIsReplaced(string kind, string container,
        EmailReadContentStorage storage) {
        const string payload = "S*GVsbG8*gd2*9ybG*Q=\r\n--=_OfficeIMO_mixed_\r\n";
        string encoded = "Content-Type: text/" + kind + "; charset=windows-1250\r\nContent-Transfer-Encoding: base64\r\n\r\n" + payload;
        string opening = "\r\n\r\n--x\r\n";
        string eml = "Subject: Damaged\r\n" + container switch {
            "" => encoded,
            "mixed" => "Content-Type: multipart/mixed; boundary=x" + opening + encoded + "\r\n" + Attachment("good.bin", "base64", "AQID") + "--x--\r\n",
            "alternative" => "Content-Type: multipart/alternative; boundary=x" + opening + "Content-Type: text/plain\r\n\r\nreadable\r\n--x\r\n" +
                encoded + "\r\n--x--\r\n",
            "related" => "Content-Type: multipart/related; boundary=x" + opening + encoded + "\r\n--x\r\nContent-Type: image/png\r\n" +
                "Content-ID: <logo>\r\nContent-Transfer-Encoding: base64\r\n\r\nAQID\r\n--x--\r\n",
            _ => "Content-Type: multipart/mixed; boundary=x" + opening + "Content-Type: text/plain\r\n\r\nouter\r\n--x\r\n" +
                "Content-Type: message/rfc822\r\n\r\nSubject: Inner\r\n" + encoded + "\r\n--x--\r\n"
        };
        using EmailDocument document = Load(eml, out _, storage);
        EmailDocument owner = container == "message" ? document.Attachments[0].EmbeddedDocument! : document;
        document.Subject = "Changed";

        byte[] saved = document.ToBytes();
        string text = Encoding.ASCII.GetString(saved);
        if (container.Length == 0) Assert.EndsWith(encoded, text, StringComparison.Ordinal);
        else Assert.Contains(encoded + "\r\n--", text, StringComparison.Ordinal);
        Assert.Equal(saved, document.ToBytes());
        using (EmailDocument reloaded = EmailDocument.Load(saved)) {
            reloaded.Subject = "Changed again";
            Assert.Equal(text.Replace("Subject: Changed", string.Empty).Length,
                Encoding.ASCII.GetString(reloaded.ToBytes()).Replace("Subject: Changed again", string.Empty).Length);
        }

        var msg = new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg };
        Assert.False(document.AnalyzeConversion(msg).CanWrite);
        msg.LossPolicy = OfficeLossPolicy.Report;
        Assert.Equal((container == "message" ? "attachment/0/" : "") + "body/" + (kind == "plain" ? "text" : kind),
            Assert.Single(document.Save(new MemoryStream(), msg).NativeDiagnostics,
                item => item.Code == "EMAIL_BODY_CONTENT_NOT_DECODED").Location);

        const string replacement = "{\\rtf1 New}";
        if (kind == "plain") owner.Body.Text = replacement;
        else if (kind == "html") owner.Body.Html = replacement;
        else owner.Body.Rtf = replacement;
        Assert.True(document.AnalyzeConversion(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }).CanWrite);
        using EmailDocument replaced = EmailDocument.Load(document.ToBytes());
        EmailBody body = (container == "message" ? replaced.Attachments[0].EmbeddedDocument! : replaced).Body;
        Assert.Equal(replacement, (kind == "plain" ? body.Text : kind == "html" ? body.Html : body.Rtf)!.Trim());
    }

    [Theory]
    [InlineData("plain")]
    [InlineData("html")]
    [InlineData("rtf")]
    public void CopyingAnUndecodedBodyIntoAnotherMessageIsReportedUntilItIsReplaced(string kind) {
        const string payload = "S*GVsbG8*gd2*9ybG*Q=";
        using EmailDocument document = Load("From: a@example.test\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n--x\r\nContent-Type: text/" + kind +
            "\r\nContent-Transfer-Encoding: base64\r\n\r\n" + payload + "\r\n" + Attachment("bad.bin", "base64", payload) + "--x--\r\n", out _);
        string location = "body/" + (kind == "plain" ? "text" : kind);
        var from = new EmailAddress("me@example.test");
        string? Location(IEnumerable<EmailDiagnostic> diagnostics) =>
            diagnostics.SingleOrDefault(item => item.Code == "EMAIL_BODY_CONTENT_NOT_DECODED")?.Location;

        var draft = document.ReplyAsHtml(from, "Hi");
        Assert.Contains(payload, draft.Document.Body.Text, StringComparison.Ordinal);
        Assert.Equal(location, Location(draft.Diagnostics));
        Assert.Null(Location(document.ReplyAsHtml(from, "Hi", new EmailHtmlCompositionOptions {
            QuoteOriginal = false }).Diagnostics));
        Assert.Contains("EMAIL_BODY_CONTENT_NOT_DECODED", document.CreateHtmlShareCopy().BodyDiagnosticCodes);
        if (kind == "html") {
            Assert.Contains("EMAIL_BODY_CONTENT_NOT_DECODED", document.CreateHtmlShareCopy(
                cleanupSelection: new OfficeIMO.ContentSafety.OfficeContentCleanupSelection(Array.Empty<string>())).BodyDiagnosticCodes);
        }

        var share = new EmailShareCopyOptions();
        share.AttachmentIndexes.Add(0);
        EmailShareCopyResult copy = document.CreateShareCopy(share);
        Assert.Equal("attachments/0", Assert.Single(copy.Diagnostics, item => item.Code == "EMAIL_ATTACHMENT_CONTENT_NOT_DECODED").Location);
        // The core composer and share copy use only the plain-text body.
        Assert.Equal(kind == "plain" ? location : null, Location(copy.Diagnostics));
        Assert.Equal(kind == "plain" ? location : null, Location(document.Forward(from, "Hi").Diagnostics));

        if (kind == "plain") document.Body.Text = "Readable";
        else if (kind == "html") document.Body.Html = "Readable";
        else document.Body.Rtf = "{\\rtf1 Readable}";
        Assert.Null(Location(document.ReplyAsHtml(from, "Hi").Diagnostics));
        Assert.Null(Location(document.CreateShareCopy().Diagnostics));
    }

    [Theory]
    [InlineData("plain", "html", "body/text body/html")]
    [InlineData("html", "html", "body/html")]
    [InlineData("html", "plain", "body/text body/html")]
    [InlineData("rtf", "plain", "body/text")]
    public void AnUndecodedPartOfAJoinedBodyIsReported(string damaged, string readable, string locations) {
        const string payload = "S*GVsbG8*gd2*9ybG*QS*GVsbG8*gd2*9ybG*Q=";
        using EmailDocument document = Load("Content-Type: multipart/mixed; boundary=x\r\n\r\n--x\r\nContent-Type: text/" + damaged +
            "\r\nContent-Transfer-Encoding: base64\r\n\r\n" + payload + "\r\n" + Attachment("a.bin", "base64", "AAEC") +
            "--x\r\nContent-Type: text/" + readable + "\r\n\r\nFooter\r\n--x--\r\n", out _);
        IEnumerable<string?> Reported(EmailFileFormat format) => document.AnalyzeConversion(new EmailSaveOptions { Format = format })
            .Diagnostics.Where(item => item.Code == "EMAIL_BODY_CONTENT_NOT_DECODED").Select(item => item.Location);

        Assert.Empty(Reported(EmailFileFormat.Eml));
        Assert.Equal(locations.Split(' '), Reported(EmailFileFormat.OutlookMsg));
        document.Body.HtmlContentId = "other@example.test";
        Assert.Equal(locations.Split(' '), Reported(EmailFileFormat.OutlookMsg));

        document.Body.Text = "Readable";
        document.Body.Html = null;
        Assert.Empty(Reported(EmailFileFormat.OutlookMsg));
    }

    [Theory]
    [InlineData("plain", true, "text")]
    [InlineData("plain", false, "text")]
    [InlineData("html", true, "html")]
    [InlineData("html", false, "html")]
    public void AnUndecodedPartInsideOneFormIsReportedUntilTheBodyIsReplaced(string type, bool damagedFirst, string kind) {
        string[] parts = { "--y\r\nContent-Type: text/" + type + "\r\nContent-Transfer-Encoding: base64\r\n\r\nS*GVsbG8*gd2*9ybG*QS*GVsbG8*gd2*9ybG*Q=\r\n",
            "--y\r\nContent-Type: text/" + type + "\r\n\r\nReadable\r\n" };
        using EmailDocument document = Load("Content-Type: multipart/alternative; boundary=x\r\n\r\n--x\r\nContent-Type: multipart/mixed; boundary=y\r\n\r\n" +
            (damagedFirst ? parts[0] + parts[1] : parts[1] + parts[0]) + "--y--\r\n--x--\r\n", out _);
        IEnumerable<string?> Reported() => document.AnalyzeConversion(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg })
            .Diagnostics.Where(item => item.Code == "EMAIL_BODY_CONTENT_NOT_DECODED").Select(item => item.Location);

        Assert.Equal(new[] { "body/" + kind }, Reported());
        Assert.Contains("EMAIL_BODY_CONTENT_NOT_DECODED", document.CreateHtmlShareCopy().BodyDiagnosticCodes);

        if (kind == "text") document.Body.Text = "Readable";
        else document.Body.Html = "Readable";
        Assert.Empty(Reported());
    }

    [Fact]
    public void RichTextOfAJoinedBodyIsReportedWhenItsFormattingIsLost() {
        using EmailDocument document = Load("Content-Type: multipart/mixed; boundary=x\r\n\r\n--x\r\nContent-Type: text/rtf\r\n\r\n{\\rtf1 {\\b Bold}}\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nFooter\r\n--x--\r\n", out _);
        bool Reported(EmailFileFormat format) => document.AnalyzeConversion(new EmailSaveOptions { Format = format })
            .Diagnostics.Any(item => item.Code == "EMAIL_BODY_RTF_FORMATTING_NOT_REPRESENTED");

        Assert.Contains("Bold", document.Body.Text, StringComparison.Ordinal);
        Assert.False(Reported(EmailFileFormat.Eml));
        Assert.True(Reported(EmailFileFormat.OutlookMsg));
    }

    [Fact]
    public void SavingAnUndecodedBodyWithoutAFinalLineBreakDoesNotAddOne() {
        using EmailDocument document = Load("Subject: Damaged\r\nContent-Transfer-Encoding: base64\r\n\r\nS*GVsbG8*gd2*9ybG*Q=", out _);
        document.Subject = "Changed";
        Assert.EndsWith("\r\n\r\nS*GVsbG8*gd2*9ybG*Q=", Encoding.ASCII.GetString(document.ToBytes()), StringComparison.Ordinal);

        var mailbox = new EmailMailbox();
        mailbox.AddMessage(new EmailMailboxEntry(document));
        mailbox.AddMessage(new EmailMailboxEntry(document));
        Assert.Equal(2, EmailMailbox.Load(new MemoryStream(mailbox.ToBytes())).Messages.Count);
    }

    [Theory]
    [InlineData("7-bit", "plain", "See you at noon.")]
    [InlineData("7-bit", "plain", "OK")]
    [InlineData("utf-8", "html", "<p>Hello</p>")]
    [InlineData("base64", "plain", "See you at noon, Jane.")]
    public void ReadableBodyWithAWrongEncodingNameStillConverts(string encoding, string kind, string content) {
        using EmailDocument document = Load("Subject: Mislabelled\r\nContent-Type: text/" + kind + "\r\nContent-Transfer-Encoding: " +
            encoding + "\r\n\r\n" + content + "\r\n", out _);
        using var output = new MemoryStream();
        document.Save(output, new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg });
        output.Position = 0;
        using EmailDocument saved = EmailDocument.Load(output);
        Assert.Equal(content, (kind == "plain" ? saved.Body.Text : saved.Body.Html)!.Trim());
    }

    [Theory]
    [InlineData("multipart/mixed; boundary=declared", "EMAIL_MIME_BOUNDARY_NOT_FOUND")]
    [InlineData("multipart/mixed", "EMAIL_MIME_BOUNDARY_MISSING")]
    public void MultipartWithoutUsableBoundaryKeepsItsTextAsTheBody(string contentType, string code) {
        string eml = "Subject: Unsplit\r\nContent-Type: " + contentType + "\r\n\r\nStill readable\r\n";
        using EmailDocument document = Load(eml, out EmailLoadReport report);

        Assert.Equal("Still readable", document.Body.Text!.Trim());
        Assert.Contains(report.NativeDiagnostics, item => item.Code == code);

        // The text is the entity's own content, not a part or a level of its own.
        using EmailDocument limited = EmailDocument.Load(Encoding.ASCII.GetBytes(eml), new EmailLoadOptions { MaxMimeDepth = 1, MaxParts = 1 });
        Assert.Equal("Still readable", limited.Body.Text!.Trim());
    }

    [Fact]
    public void ReceivedDateIsFoundPastAParenthesisInAQuotedString() {
        using EmailDocument document = Load("Received: from \"(\" by mx.example.test; Mon, 02 Mar 2026 10:15:30 +0000 (never; closed\r\n\r\nbody", out _);

        Assert.Equal(new DateTimeOffset(2026, 3, 2, 10, 15, 30, TimeSpan.Zero), document.ReceivedDate);
    }

    [Fact]
    public void ArtifactsWithoutAReadableMessageStillThrow() {
        Assert.Throws<OfficeInvalidFileException>(() => EmailDocument.Load(Encoding.ASCII.GetBytes("no header here")));
        Assert.Throws<OfficeInvalidFileException>(() => EmailDocument.Load(
            new MemoryStream(Encoding.ASCII.GetBytes("14\nno header here")), new EmailLoadOptions { SourceName = "message.emlx" }));
        Assert.Throws<OfficeInvalidFileException>(() => EmailMailbox.Load(Encoding.ASCII.GetBytes("Subject: not a mailbox\n\nbody\n")));
        Assert.Throws<OfficeInvalidFileException>(() => EmailMailbox.Load(
            Encoding.ASCII.GetBytes("From a@example.test Mon Mar 02 10:00:00 2026\n").Concat(new byte[] { 0x78, 0x9F, 0x3E, 0x22 }).ToArray()));
        Assert.Throws<OfficeLimitExceededException>(() => EmailMailbox.Load(Encoding.ASCII.GetBytes(
            "From a@example.test Mon Mar 02 10:00:00 2026\n>From " + new string('a', 100) + "\nSubject: Small\n\nbody"),
            new EmailMailboxLoadOptions { LoadOptions = new EmailLoadOptions { MaxInputBytes = 64 } }));
        Assert.Throws<OfficeLimitExceededException>(() => EmailDocument.Load(Encoding.ASCII.GetBytes(
            "Content-Type: multipart/mixed; boundary=x\r\n\r\n" + Attachment("large.bin", "base64", "AAAAAAAAAAAA") + "--x--\r\n"),
            new EmailLoadOptions { MaxAttachmentBytes = 4 }));
    }

    [Fact]
    public void OneDamagedMessageDoesNotRejectTheMailbox() {
        const string mbox = "From a@example.test Mon Mar 02 10:00:00 2026\nSubject: First\n\none\n\n" +
            "From b@example.test Mon Mar 02 10:01:00 2026\nSubject: Damaged\nContent-Type: application/octet-stream; name=b.bin\n" +
            "Content-Transfer-Encoding: base64\n\n***\n\n" +
            "From c@example.test Mon Mar 02 10:02:00 2026\n>From c@example.test Mon Mar 02 09:00:00 2026\nSubject: Forwarded\n\nthree\n\n" +
            "From d@example.test Mon Mar 02 10:03:00 2026\n>From Alice\nremaining body\n\n" +
            "From e@example.test Mon Mar 02 10:04:00 2026\n>From Bob\n\nlast\n";
        EmailLoadReport? report = null;

        using EmailMailbox mailbox = EmailMailbox.Load(Encoding.ASCII.GetBytes(mbox), new EmailMailboxLoadOptions {
            OnReport = delivered => report = (EmailLoadReport)delivered
        });

        Assert.Equal(new[] { "First", "Damaged", "Forwarded", null, null }, mailbox.Messages.Select(entry => entry.Document.Subject));
        Assert.Equal("three", mailbox.Messages[2].Document.Body.Text!.Trim());
        Assert.Equal("From Alice\nremaining body", mailbox.Messages[3].Document.Body.Text!.Trim());
        Assert.Equal("From Bob\n\nlast", mailbox.Messages[4].Document.Body.Text!.Trim());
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
    [InlineData("Local:alice;,Remote:Bob <bob@example.test>;", "|alice;Bob|bob@example.test")]
    [InlineData("alice; Doe, Bob <bob@example.test>", "|alice;Doe, Bob|bob@example.test")]
    public void MalformedAddressListsKeepEveryMailbox(string value, string expected) {
        using EmailDocument document = Load("To: " + value + "\r\n\r\nbody", out EmailLoadReport report);

        Assert.Equal(expected, string.Join(";", document.Recipients.Select(item => item.Address.DisplayName + "|" + item.Address.Address)));
        Assert.Empty(report.NativeDiagnostics);
    }

    [Theory]
    [InlineData("Alice <alice@example.test>, Bob <bob@example.test>")]
    [InlineData("Authors: Alice <alice@example.test>, Bob <bob@example.test>;")]
    [InlineData("alice@example.test, Bob <bob@example.test>")]
    [InlineData("Alice <alice@example.test> Bob <bob@example.test>")]
    [InlineData("alice@example.test; bob@example.test")]
    [InlineData("Sales Team <>, Alice <alice@example.test>, Bob <bob@example.test>")]
    public void SeveralAuthorsGiveTheFirstAsFromAndSurviveARewrite(string from) {
        using EmailDocument document = Load("From: " + from + "\r\nSubject: Joint\r\n\r\nbody", out _);

        Assert.Equal("alice@example.test", document.From?.Address);
        string rewritten = Encoding.ASCII.GetString(document.ToBytes(new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains("From: " + from + "\r\n", rewritten, StringComparison.Ordinal);

        document.From = new EmailAddress("carol@example.test");
        Assert.False(document.AnalyzeConversion(new EmailSaveOptions()).CanWrite);
    }

    [Theory]
    [InlineData("Doe, Jane <jane@example.test>", "Doe, Jane", 0)]
    [InlineData("Doe/Sales, Jane <jane@example.test>", "Doe/Sales, Jane", 0)]
    [InlineData("Doe/Sales, Jane@HQ <jane@example.test>", "Doe/Sales, Jane@HQ", 0)]
    [InlineData("jane@example.test <jane@example.test>", "jane@example.test", 0)]
    [InlineData("bad>, jane@example.test", null, 1)]
    public void AnAuthorIsReadFromAMalformedField(string from, string? displayName, int warnings) {
        using EmailDocument document = Load("From: " + from + "\r\n\r\nbody", out EmailLoadReport report);

        Assert.Equal("jane@example.test", document.From?.Address);
        Assert.Equal(displayName, document.From?.DisplayName);
        Assert.Equal(warnings, report.NativeDiagnostics.Count(item => item.Code == "EMAIL_MIME_ADDRESS_INVALID"));
    }

    [Theory]
    [InlineData("Name ", ' ', " Surname jane@example.test")]
    [InlineData("jane@example.test", ':', "")]
    public async Task LongRunsInAnAddressListDoNotStallTheReader(string start, char repeated, string end) {
        Task<List<EmailAddress>> parsing = Task.Run(() =>
            MimeAddressParser.ParseMany(start + new string(repeated, 1_000_000) + end).ToList());

        // The work must grow with the length, not with its square, which would take minutes.
        Assert.Same(parsing, await Task.WhenAny(parsing, Task.Delay(TimeSpan.FromSeconds(30))));
        Assert.Equal("jane@example.test", (await parsing)[0].Address?.TrimEnd(':'));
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

    [Theory]
    [InlineData(EmailReadContentStorage.Memory)]
    [InlineData(EmailReadContentStorage.TemporaryFiles)]
    public void AnUndecodedBodyKeepsTheDoubledCarriageReturnsThatWereSent(EmailReadContentStorage storage) {
        string line = new string('Q', 60);
        string sent = line + "\r\r\n" + line;
        const string Header = "Content-Transfer-Encoding: x-opaque\r\r\n\r\r\n";

        using EmailDocument document = Load("Subject: Q\r\r\n" + Header + sent, out _, storage);

        Assert.Equal(line + "\r\n" + line, document.Body.Text);
        Assert.EndsWith("\r\n\r\n" + sent, Encoding.ASCII.GetString(document.ToBytes()).TrimEnd('\r', '\n'), StringComparison.Ordinal);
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

    [Fact]
    public void MessagesNestedInsideManyMultipartsAreKeptWithoutParsingEveryLevel() {
        var source = new StringBuilder();
        for (int message = 0; message < 8; message++) {
            source.Append("Subject: Level ").Append(message).Append("\n");
            for (int part = 0; part < 40; part++)
                source.AppendFormat("Content-Type: multipart/mixed; boundary=b{0}x{1}\n\n--b{0}x{1}\n", message, part);
            source.Append("Content-Type: message/rfc822\n\n");
        }
        source.Append("Subject: Innermost\n\nbody");

        using EmailDocument document = Load(source.ToString(), out EmailLoadReport report);

        Assert.Equal("Level 0", document.Subject);
        Assert.Contains(report.NativeDiagnostics, item => item.Code == "EMAIL_MIME_NESTED_MESSAGE_LIMIT");
        int levels = 0;
        EmailAttachment attachment = Assert.Single(document.Attachments);
        for (; attachment.EmbeddedDocument is { } embedded; levels++) attachment = Assert.Single(embedded.Attachments);
        Assert.InRange(levels, 1, 7);
        Assert.Contains("Innermost", Encoding.ASCII.GetString(attachment.Content!), StringComparison.Ordinal);
    }
}
