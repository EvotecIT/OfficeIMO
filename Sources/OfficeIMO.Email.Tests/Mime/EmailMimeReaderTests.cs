using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailMimeReaderTests {
    [Fact]
    public void ReadsMultipartAlternativesAndAttachmentsWithStandardEncodings() {
        const string eml = "From: =?utf-8?B?Sm9zw6kgU2VuZGVy?= <sender@example.com>\r\n" +
            "To: Alice <alice@example.com>, bob@example.com\r\n" +
            "Cc: Team <team@example.com>\r\n" +
            "Subject: =?utf-8?B?UsOpc3Vtw6k=?=\r\n" +
            "X-Trace: first\r\n" +
            "X-Trace: second\r\n" +
            "Message-ID: <sample@example.com>\r\n" +
            "Date: Fri, 10 Jul 2026 12:30:00 +0200\r\n" +
            "MIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=outer\r\n\r\n" +
            "preamble\r\n--outer\r\n" +
            "Content-Type: multipart/alternative; boundary=inner\r\n\r\n" +
            "--inner\r\nContent-Type: text/plain; charset=utf-8\r\n" +
            "Content-Transfer-Encoding: quoted-printable\r\n\r\nHello =C5=BC=C3=B3=C5=82=C4=87\r\n" +
            "--inner\r\nContent-Type: text/html; charset=utf-8\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nPHA+SGVsbG88L3A+\r\n" +
            "--inner--\r\n" +
            "--outer\r\nContent-Type: application/octet-stream\r\n" +
            "Content-Disposition: attachment; filename*=utf-8''c%C3%A9.txt\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nAQIDBA==\r\n" +
            "--outer--\r\nepilogue\r\n";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(eml));

        Assert.Equal(EmailFileFormat.Eml, result.Document.Format);
        Assert.Equal("Résumé", result.Document.Subject);
        Assert.Equal("José Sender", result.Document.From!.DisplayName);
        Assert.Equal("sender@example.com", result.Document.From.Address);
        Assert.Equal(3, result.Document.Recipients.Count);
        Assert.Equal("Hello żółć", result.Document.Body.Text!.Trim());
        Assert.Equal("<p>Hello</p>", result.Document.Body.Html!.Trim());
        Assert.Equal(2, result.Document.Headers.Count(header => header.Name == "X-Trace"));
        EmailAttachment attachment = Assert.Single(result.Document.Attachments);
        Assert.Equal("cé.txt", attachment.FileName);
        Assert.Equal(new byte[] { 1, 2, 3, 4 }, attachment.Content);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void PreservesNamedMultipartEntitiesAsSingleAttachments() {
        const string eml = "Subject: multipart attachment\r\n" +
            "Content-Type: multipart/mixed; boundary=outer\r\n\r\n" +
            "--outer\r\nContent-Type: text/plain\r\n\r\nmessage body\r\n" +
            "--outer\r\nContent-Type: multipart/report; boundary=report; name=delivery-report.mime\r\n" +
            "Content-Disposition: attachment; filename=delivery-report.mime\r\n\r\n" +
            "--report\r\nContent-Type: text/plain\r\n\r\ninner report\r\n" +
            "--report\r\nContent-Type: text/plain; name=details.txt\r\n" +
            "Content-Disposition: attachment; filename=details.txt\r\n\r\ndetails\r\n" +
            "--report--\r\n--outer--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("message body", document.Body.Text!.Trim());
        EmailAttachment attachment = Assert.Single(document.Attachments);
        Assert.Equal("delivery-report.mime", attachment.FileName);
        Assert.Equal("multipart/report", attachment.ContentType);
        Assert.Equal("report", attachment.ContentTypeParameters["boundary"]);
        Assert.Contains("inner report", Encoding.ASCII.GetString(Assert.IsType<byte[]>(attachment.Content)),
            StringComparison.Ordinal);

        byte[] rewritten = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml,
            out EmailSaveReport writeResult);
        EmailAttachment rewrittenAttachment = Assert.Single(new EmailDocumentReader().ReadDocument(rewritten).Document.Attachments);
        Assert.DoesNotContain(writeResult.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_MULTIPART_ATTACHMENT_WRITTEN_OPAQUE");
        Assert.Equal("multipart/report", rewrittenAttachment.ContentType);
        Assert.Equal("report", rewrittenAttachment.ContentTypeParameters["boundary"]);
        Assert.Equal(attachment.Content, rewrittenAttachment.Content);
    }

    [Fact]
    public void ReadsEmbeddedMessageAsStructuredAttachment() {
        const string eml = "Subject: Parent\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nParent body\r\n" +
            "--x\r\nContent-Type: message/rfc822; name=child.eml\r\n" +
            "Content-Disposition: attachment; filename=child.eml\r\n\r\n" +
            "From: child@example.com\r\nSubject: Child\r\nContent-Type: text/plain\r\n\r\nChild body\r\n" +
            "--x--\r\n";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        EmailAttachment attachment = Assert.Single(result.Document.Attachments);
        Assert.Equal("child.eml", attachment.FileName);
        Assert.NotNull(attachment.EmbeddedDocument);
        Assert.Equal("Child", attachment.EmbeddedDocument!.Subject);
        Assert.Equal("Child body", attachment.EmbeddedDocument.Body.Text!.Trim());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ReportsUnrecoverableMalformedBase64AsAnError(bool includeAttachmentContent) {
        const string eml = "Subject: malformed\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: application/octet-stream\r\nContent-Transfer-Encoding: base64\r\n\r\n%%%\r\n";

        EmailReadResult result = new EmailDocumentReader(new EmailLoadOptions {
            IncludeAttachmentContent = includeAttachmentContent
        }).ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.True(result.HasErrors);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_BASE64_INVALID" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_BOUNDARY_NOT_CLOSED");
        Assert.Single(result.Document.Attachments);
    }

    [Fact]
    public void PreservesSingleCharacterBase64PayloadAsInvalid() {
        const string eml = "Subject: malformed remainder\r\n" +
            "Content-Type: application/octet-stream\r\n" +
            "Content-Disposition: attachment; filename=invalid.bin\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nA";

        using EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_BASE64_INVALID" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Equal(new byte[] { (byte)'A' }, Assert.Single(result.Document.Attachments).Content);
    }

    [Fact]
    public void DecodesLegacyCodePagesWithoutPriorMsgInitialization() {
        string encoded = Convert.ToBase64String(new byte[] { 0x5A, 0x61, 0xBF, 0xF3, 0xB3, 0xE6 });
        string eml = string.Concat("Subject: =?windows-1250?B?", encoded, "?=\r\n\r\nbody");

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Equal("Zażółć", result.Document.Subject);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_CHARSET_UNSUPPORTED");
    }

    [Fact]
    public void IgnoresWhitespaceBetweenAdjacentEncodedWords() {
        string first = Convert.ToBase64String(Encoding.UTF8.GetBytes("Zaż"));
        string second = Convert.ToBase64String(Encoding.UTF8.GetBytes("ółć"));
        string eml = string.Concat("Subject: =?utf-8?B?", first, "?=  \t=?utf-8?B?", second, "?=\r\n\r\nbody");

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Equal("Zażółć", result.Document.Subject);
    }

    [Fact]
    public void JoinsMultiByteCharactersSplitAcrossAdjacentEncodedWords() {
        // 日本語 in UTF-8 split inside 本 across the utf8 and utf-8 labels, and in ISO-2022-JP with the escape sequence
        // only in the first word.
        byte[] utf8 = Encoding.UTF8.GetBytes("日本語");
        byte[] jis = { 0x1B, 0x24, 0x42, 0x46, 0x7C, 0x4B, 0x5C, 0x38, 0x6C, 0x1B, 0x28, 0x42 };
        string eml = string.Concat(
            "Subject: =?utf8?B?", Convert.ToBase64String(utf8, 0, 4), "?=\r\n =?utf-8*ja?B?", Convert.ToBase64String(utf8, 4, 5), "?=\r\n",
            "Comments: =?ISO-2022-JP?B?", Convert.ToBase64String(jis, 0, 5), "?= =?ISO-2022-JP?B?", Convert.ToBase64String(jis, 5, 7), "?=\r\n\r\nbody");

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Equal("日本語", result.Document.Subject);
        Assert.Contains(result.Document.Headers, header => header.Name == "Comments" && header.Value == "日本語");
    }

    [Theory]
    [InlineData("single")]
    [InlineData("multipart")]
    [InlineData("text-attachment")]
    [InlineData("preamble")]
    [InlineData("multipart-attachment")]
    [InlineData("boundary-prefix")]
    public void DecodesRawLegacyHeadersWithTheCharsetTheMessageDeclares(string layout) {
        // Japanese mailers write raw Shift-JIS in Subject and From without encoded-words. The charset comes from the
        // inline text part. An attachment, a charset inside a quoted parameter or body text naming another charset
        // must not supply it, because Latin-1 would accept the bytes and corrupt the subject.
        byte[] subject = { 0x93, 0xFA, 0x96, 0x7B };
        string latin1Attachment = "--b\r\nContent-Type: text/plain; charset=iso-8859-1\r\nContent-Disposition: attachment; filename=a.txt\r\n\r\ndata\r\n";
        string textPart = "--b\r\nContent-Type: text/plain; charset=Shift_JIS\r\n\r\nbody\r\n--b--\r\n";
        string contentType = layout switch {
            "single" => "Content-Type: text/plain;\r\n charset=\"shift-jis\"; name=\"x; charset=iso-8859-1\"\r\n\r\nbody",
            "multipart" => "Content-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: application/octet-stream; charset=iso-8859-1\r\n\r\ndata\r\n" + textPart,
            "text-attachment" => "Content-Type: multipart/mixed; boundary=b\r\n\r\n" + latin1Attachment + textPart,
            "preamble" => "Content-Type: multipart/mixed; boundary=b\r\n\r\nContent-Type: text/plain; charset=iso-8859-1\r\n\r\n" + textPart,
            "multipart-attachment" => "Content-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: multipart/alternative; boundary=c\r\n" +
                "Content-Disposition: attachment\r\n\r\n--c\r\nContent-Type: text/plain; charset=iso-8859-1\r\n\r\ndata\r\n--c--\r\n" + textPart,
            // A body line that only starts with the delimiter is not a boundary, so what follows it is not a header.
            _ => "Content-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: application/octet-stream\r\n\r\n" +
                "--b-not-a-boundary\r\nContent-Type: text/plain; charset=iso-8859-1\r\n\r\ndata\r\n" + textPart
        };
        byte[] eml = Encoding.ASCII.GetBytes("Subject: ").Concat(subject)
            .Concat(Encoding.ASCII.GetBytes("\r\n" + contentType)).ToArray();

        EmailReadResult result = new EmailDocumentReader().ReadDocument(eml);

        Assert.Equal("日本", result.Document.Subject);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_HEADER_CHARSET_FALLBACK");
    }

    [Theory]
    [InlineData("us-ascii", new byte[] { 0xC5, 0x81, 0xC3, 0xB3, 0x64, 0xC5, 0xBA }, "Łódź", "EMAIL_MIME_CHARSET_MISMATCH")]
    [InlineData("gb2312", new byte[] { 0x95, 0x32, 0x90, 0x31 }, "\U00020087", "EMAIL_MIME_CHARSET_MISMATCH")]
    [InlineData("utf-8", new byte[] { 0x41, 0xFF }, "A\uFFFD", "EMAIL_MIME_CHARSET_INVALID_BYTES")]
    public void DecodesBodiesWhoseBytesDoNotMatchTheDeclaredCharset(string charset, byte[] body, string expected, string code) {
        byte[] eml = Encoding.ASCII.GetBytes("Subject: s\r\nContent-Type: text/plain; charset=" + charset +
            "\r\nContent-Transfer-Encoding: 8bit\r\n\r\n").Concat(body).ToArray();

        EmailReadResult result = new EmailDocumentReader().ReadDocument(eml);

        Assert.Equal(expected, result.Document.Body.Text);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == code);
    }

    [Fact]
    public void ReadsRawUtf8HeadersAndUsesTopmostReceivedTimestamp() {
        const string eml = "From: José <jose@example.com>\r\n" +
            "Subject: Café\r\n" +
            "Received: from final.example; Fri, 10 Jul 2026 12:30:00 +0000\r\n" +
            "Received: from origin.example; Fri, 10 Jul 2026 10:00:00 +0000\r\n\r\nbody";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(eml)).Document;

        Assert.Equal("Café", document.Subject);
        Assert.Equal("José", document.From!.DisplayName);
        Assert.Equal(new DateTimeOffset(2026, 7, 10, 12, 30, 0, TimeSpan.Zero), document.ReceivedDate);
    }

    [Theory]
    [InlineData("Fri, 10 Jul 2026 12:30:00 -0800 (PST)", "2026-07-10T12:30:00.0000000-08:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 +0000 (UTC)", "2026-07-10T12:30:00.0000000+00:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 -0800 (Pacific (Standard\\) Time)", "2026-07-10T12:30:00.0000000-08:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 UT", "2026-07-10T12:30:00.0000000+00:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 GMT", "2026-07-10T12:30:00.0000000+00:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 EST", "2026-07-10T12:30:00.0000000-05:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 PDT", "2026-07-10T12:30:00.0000000-07:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 Z", "2026-07-10T12:30:00.0000000+00:00")]
    [InlineData("Mon, 10 Jul 2026 12:30:00 +0100", "2026-07-10T12:30:00.0000000+01:00")]
    [InlineData("Fri,10 Jul 2026 12:30:00 +0100", "2026-07-10T12:30:00.0000000+01:00")]
    [InlineData("10 jul 26 12:30 +0100", "2026-07-10T12:30:00.0000000+01:00")]
    [InlineData("10 Jul 1999 12:30:00 +0100", "1999-07-10T12:30:00.0000000+01:00")]
    [InlineData("10 Jul 99 12:30:00 +0100", "1999-07-10T12:30:00.0000000+01:00")]
    [InlineData("10 Jul 126 12:30:00 +0100", "2026-07-10T12:30:00.0000000+01:00")]
    [InlineData("Fri, 10 Jul 2026 23:59:60 +0000", "2026-07-10T23:59:59.0000000+00:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00", "2026-07-10T12:30:00.0000000+00:00")]
    [InlineData("2026-07-10T12:30:00+02:00", "2026-07-10T12:30:00.0000000+02:00")]
    [InlineData("10 Jul 2026 01:30 PM", "2026-07-10T13:30:00.0000000+00:00")]
    [InlineData("10 Jul 2026 12(hour) : 30 EST", "2026-07-10T12:30:00.0000000-05:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 +0100 (queue; retry)", "2026-07-10T12:30:00.0000000+01:00")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 +0100 (CET", "2026-07-10T12:30:00.0000000+01:00")]
    [InlineData("10 Jul 2026 12:30:00 +0100 (queue; retry, 11 Jul 2026 12:30:00 -0800", "2026-07-10T12:30:00.0000000+01:00")]
    public void ReadsRfc5322Dates(string date, string expected) {
        string eml = "From: sender@example.com\r\n" +
            "Received: from final.example; " + date + "\r\n" +
            "Date: " + date + "\r\n\r\nbody";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(eml));

        Assert.Equal(expected, result.Document.Date?.ToString("o", CultureInfo.InvariantCulture));
        Assert.Equal(expected, result.Document.ReceivedDate?.ToString("o", CultureInfo.InvariantCulture));
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_DATE_INVALID");
    }

    [Theory]
    [InlineData("from \"relay;(one\" by final.example; Fri, 10 Jul 2026 12:30:00 +0000")]
    [InlineData("from \"relay(one\" by final.example (queue); Fri, 10 Jul 2026 12:30:00 +0000 (UTC; checked)")]
    [InlineData("from \"relay by final.example (queue); Fri, 10 Jul 2026 12:30:00 +0000 (UTC; checked)")]
    [InlineData("from origin.example; by final.example (broken; Fri, 10 Jul 2026 12:30:00 +0000")]
    public void FindsTheReceivedDateAroundParentheses(string received) {
        string eml = "From: sender@example.com\r\nReceived: " + received + "\r\n\r\nbody";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(eml)).Document;

        Assert.Equal(new DateTimeOffset(2026, 7, 10, 12, 30, 0, TimeSpan.Zero), document.ReceivedDate);
    }

    [Theory]
    [InlineData("Fri, 31 Feb 2026 12:30:00 +0000")]
    [InlineData("Fri, 10 Foo 2026 12:30:00 +0000")]
    [InlineData("Fri, 10 Jul 2026 24:30:00 +0000")]
    [InlineData("Fri, 10 Jul 2026 12:30:00 (sent -0800")]
    [InlineData("not a date")]
    public void ReportsDatesThatAreNotRfc5322(string date) {
        string eml = "From: sender@example.com\r\nDate: " + date + "\r\n\r\nbody";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(eml));

        Assert.Null(result.Document.Date);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_DATE_INVALID");
    }

    [Fact]
    public void WritesTheDateItRead() {
        const string eml = "From: sender@example.com\r\nDate: Fri, 10 Jul 2026 12:30:00 -0800 (PST)\r\n\r\nbody";
        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.UTF8.GetBytes(eml)).Document;

        string written = Encoding.UTF8.GetString(document.ToBytes());

        Assert.Contains("Date: Fri, 10 Jul 2026 12:30:00 -0800\r\n", written, StringComparison.Ordinal);
    }

    [Fact]
    public void DecodesRfc2231ContinuationAfterJoiningEncodedSegments() {
        const string eml = "Subject: continuation\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nbody\r\n" +
            "--x\r\nContent-Type: application/octet-stream\r\n" +
            "Content-Disposition: attachment; filename*0*=utf-8''price-%E2%82; filename*1*=%AC.txt\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nAQ==\r\n--x--\r\n";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Equal("price-€.txt", Assert.Single(result.Document.Attachments).FileName);
        Assert.DoesNotContain(result.Diagnostics,
            diagnostic => diagnostic.Code == MimeValueParser.DuplicateSecurityParameterDiagnosticCode);
    }

    [Theory]
    [InlineData("filename*=''plain%20name.bin", "plain name.bin")]
    [InlineData("filename*='en'plain%20name.bin", "plain name.bin")]
    [InlineData("filename*=utf-8'en'caf%C3%A9.bin", "café.bin")]
    [InlineData("filename*0*=''caf%C3%A9; filename*1*=.bin", "café.bin")]
    public void DecodesRfc2231ValuesWithABlankCharsetOrLanguage(string parameter, string expected) {
        string eml = "Subject: blank charset\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: application/octet-stream\r\n" +
            "Content-Disposition: attachment; " + parameter + "\r\n\r\n" +
            "content";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Equal(expected, Assert.Single(result.Document.Attachments).FileName);
        Assert.DoesNotContain(result.Diagnostics, diagnostic =>
            diagnostic.Code == MimeValueParser.InvalidExtendedParameterDiagnosticCode);
    }

    [Fact]
    public void MixedRfc2231ContinuationKeepsUnencodedSegmentsLiteralAndReportsAmbiguity() {
        const string eml = "Subject: mixed continuation\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: application/octet-stream\r\n" +
            "Content-Disposition: attachment; filename*0*=utf-8''safe; filename*1=%2Etxt\r\n\r\n" +
            "content";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Equal("safe%2Etxt", Assert.Single(result.Document.Attachments).FileName);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == MimeValueParser.InvalidExtendedParameterDiagnosticCode);
    }

    [Fact]
    public void PrefersExtendedFilenameWhenThePlainFallbackAppearsLater() {
        const string eml = "Subject: extended filename\r\n" +
            "Content-Type: application/octet-stream\r\n" +
            "Content-Disposition: attachment; filename*=utf-8''caf%C3%A9.txt; filename=cafe.txt\r\n\r\n" +
            "content";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("café.txt", Assert.Single(document.Attachments).FileName);
    }

    [Fact]
    public void AcceptsUtf8BomWithoutPollutingTheFirstHeaderName() {
        byte[] message = Encoding.UTF8.GetPreamble()
            .Concat(Encoding.UTF8.GetBytes("Subject: BOM message\r\nFrom: sender@example.com\r\n\r\nbody"))
            .ToArray();

        EmailReadResult result = new EmailDocumentReader().ReadDocument(message);

        Assert.Equal(EmailFileFormat.Eml, result.Document.Format);
        Assert.Equal("BOM message", result.Document.Subject);
        Assert.Contains(result.Document.Headers, header => header.Name == "Subject");
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_FORMAT_UNKNOWN" ||
            diagnostic.Code == "EMAIL_MIME_HEADER_MALFORMED");
    }

    [Fact]
    public void IgnoresHeaderLineWhoseFieldNameIsOnlyWhitespace() {
        byte[] message = Encoding.ASCII.GetBytes(" : stray\r\nSubject: After the stray line\r\n\r\nbody");

        EmailReadResult result = new EmailDocumentReader().ReadDocument(message);

        Assert.Equal("After the stray line", result.Document.Subject);
        Assert.DoesNotContain(result.Document.Headers, header => string.IsNullOrWhiteSpace(header.Name));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_HEADER_MALFORMED");
    }

    [Fact]
    public void SplitsRawAddressListsBeforeDecodingDisplayNames() {
        const string eml = "To: =?utf-8?B?RG9lLCBKb2hu?= <john@example.com>, Jane <jane@example.com>\r\n\r\nbody";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal(2, document.Recipients.Count);
        Assert.Equal("Doe, John", document.Recipients[0].Address.DisplayName);
        Assert.Equal("john@example.com", document.Recipients[0].Address.Address);
        Assert.Equal("jane@example.com", document.Recipients[1].Address.Address);
    }

    [Fact]
    public void KeepsLiteralCommasInsideQEncodedDisplayNames() {
        const string eml = "To: =?utf-8?Q?Doe,_John?= <john@example.com>, Jane <jane@example.com>\r\n\r\nbody";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal(2, document.Recipients.Count);
        Assert.Equal("Doe, John", document.Recipients[0].Address.DisplayName);
        Assert.Equal("john@example.com", document.Recipients[0].Address.Address);
        Assert.Equal("jane@example.com", document.Recipients[1].Address.Address);
    }

    [Fact]
    public void ParsesEncodedDisplayNamesThatDecodeToAngleBrackets() {
        const string eml = "To: =?utf-8?Q?Team_=3CEU=3E?= <team@example.com>\r\n\r\nbody";

        EmailRecipient recipient = Assert.Single(
            new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document.Recipients);

        Assert.Equal("team@example.com", recipient.Address.Address);
        Assert.Equal("Team <EU>", recipient.Address.DisplayName);
    }

    [Fact]
    public void Rejects_hostile_folded_encoded_words_as_bogus_recipients() {
        string hostile = string.Join("\r\n\t", Enumerable.Repeat(
            "=?utf-8?Q?date=3E2017-08-20T10:08:28.617=3C/pr?=", 100));
        string eml = "To: Test <test@example.com>,\r\n\t" + hostile + "\r\n\r\nbody";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Equal("test@example.com", Assert.Single(result.Document.Recipients).Address.Address);
        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_MIME_ADDRESS_INVALID" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
    }

    [Fact]
    public void PreservesCidTextPartsAsInlineAttachments() {
        const string eml = "Subject: related\r\nContent-Type: multipart/related; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<p>body</p>\r\n" +
            "--x\r\nContent-Type: text/plain; charset=utf-8\r\nContent-ID: <caption>\r\n\r\ninline caption\r\n" +
            "--x--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("<p>body</p>", document.Body.Html!.Trim());
        Assert.Null(document.Body.Text);
        EmailAttachment attachment = Assert.Single(document.Attachments);
        Assert.True(attachment.IsInline);
        Assert.Equal("caption", attachment.ContentId);
        Assert.Equal("inline caption", Encoding.UTF8.GetString(Assert.IsType<byte[]>(attachment.Content)).Trim());
    }

    [Fact]
    public void TreatsCidTextPartsOutsideMultipartRelatedAsBodies() {
        const string eml = "Subject: alternative\r\nContent-Type: multipart/alternative; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain; charset=utf-8\r\nContent-ID: <plain>\r\n\r\nplain body\r\n" +
            "--x\r\nContent-Type: text/html; charset=utf-8\r\nContent-ID: <html>\r\n\r\n<p>html body</p>\r\n" +
            "--x--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("plain body", document.Body.Text!.Trim());
        Assert.Equal("<p>html body</p>", document.Body.Html!.Trim());
        Assert.Empty(document.Attachments);
    }

    [Fact]
    public void TreatsInlineTextWithoutAttachmentIdentityAsBody() {
        const string eml = "Subject: inline body\r\nContent-Type: text/plain; charset=utf-8\r\n" +
            "Content-Disposition: inline\r\n\r\nbody text";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("body text", document.Body.Text);
        Assert.Empty(document.Attachments);
    }

    [Theory]
    [InlineData("text/plain", "First text", "text/plain", "Last text", "First text\r\nLast text", null)]
    [InlineData("text/html", "<p>First</p>", "text/plain", "1 < 2", null, "<p>First</p>")]
    public void ShowsTheTextBeforeAndAfterAPictureInOrderAndWritesTheSamePartsAgain(string firstType, string first, string lastType,
        string last, string? expectedText, string? expectedHtmlStart) {
        string eml = "Subject: Pictures between the lines\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: " + firstType + "; charset=utf-8\r\n\r\n" + first + "\r\n" +
            "--x\r\nContent-Type: image/png; name=dot.png\r\nContent-Disposition: inline; filename=dot.png\r\n" +
            "Content-Transfer-Encoding: base64\r\n\r\nAAECAw==\r\n" +
            "--x\r\nContent-Type: " + lastType + "; charset=utf-8\r\n\r\n" + last + "\r\n--x--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;
        using var streamed = new EmailDocumentReader().ReadDocument(new MemoryStream(Encoding.ASCII.GetBytes(eml)),
            EmailReadContentStorage.TemporaryFiles, "message.eml");
        byte[] written = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = false }).ToBytes(document);
        EmailDocument reopened = new EmailDocumentReader().ReadDocument(written).Document;

        foreach (EmailDocument read in new[] { document, streamed.Document, reopened }) {
            Assert.Equal("dot.png", Assert.Single(read.Attachments).FileName);
            if (expectedText != null) Assert.Equal(expectedText, read.Body.Text);
            if (expectedHtmlStart != null) {
                Assert.StartsWith(expectedHtmlStart, read.Body.Html, StringComparison.Ordinal);
                Assert.Contains("1 &lt; 2", read.Body.Html, StringComparison.Ordinal);
            }
        }
        // Other programs find the same parts in the same order.
        string output = Encoding.ASCII.GetString(written);
        int image = output.IndexOf("Content-Type: image/png", StringComparison.Ordinal);
        Assert.InRange(output.IndexOf(first, StringComparison.Ordinal), 0, image);
        Assert.True(output.IndexOf(last, StringComparison.Ordinal) > image);
    }

    [Theory]
    [InlineData("{html:a}{html:b}", 2)]
    [InlineData("{alternative:a}{alternative:b}", 2)]
    [InlineData("{html:a}{file}{alternative:b}{text}", 3)]
    [InlineData("{text}{html:a}{html:b}", 2)]
    [InlineData("{rtf}{file}{text}", 1)]
    public void AMessageWithSeveralBodiesCanBeSavedAgainAndAgain(string layout, int files) {
        string Related(string id) => "Content-Type: multipart/related; boundary=r" + id + "; type=\"text/html\"\r\n\r\n" +
            "--r" + id + "\r\nContent-Type: text/html\r\n\r\n<p>Body " + id + " <img src=\"cid:" + id + "@example.test\"></p>\r\n" +
            "--r" + id + "\r\nContent-Type: image/png; name=" + id + ".png\r\nContent-ID: <" + id + "@example.test>\r\n\r\nPNG\r\n--r" + id + "--\r\n";
        string parts = Regex.Replace(layout, @"\{(\w+):?(\w?)\}", match => "--x\r\n" + (match.Groups[1].Value switch {
            "html" => Related(match.Groups[2].Value),
            "alternative" => "Content-Type: multipart/alternative; boundary=v" + match.Groups[2].Value + "\r\n\r\n--v" + match.Groups[2].Value +
                "\r\nContent-Type: text/plain\r\n\r\nBody " + match.Groups[2].Value + "\r\n--v" + match.Groups[2].Value + "\r\n" +
                Related(match.Groups[2].Value) + "--v" + match.Groups[2].Value + "--\r\n",
            "file" => "Content-Type: application/pdf; name=file.pdf\r\nContent-Disposition: attachment; filename=file.pdf\r\n\r\nPDF\r\n",
            "rtf" => "Content-Type: text/rtf\r\n\r\n{\\rtf1 Rich}\r\n",
            _ => "Content-Type: text/plain\r\n\r\nPlain\r\n"
        }));
        byte[] source = Encoding.ASCII.GetBytes("Subject: Bodies\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" + parts + "--x--\r\n");
        var strict = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = false, LossPolicy = OfficeLossPolicy.Fail });
        EmailDocument original = EmailDocument.Load(source);

        // No single form of a joined body may hide a part of the message.
        Assert.Null(original.Body.Rtf);
        EmailDocument read = original;
        for (int round = 0; round < 3; round++) {
            byte[] written = strict.ToBytes(read);
            Assert.Equal(layout.Contains("{rtf}", StringComparison.Ordinal), Encoding.ASCII.GetString(written).Contains("Content-Type: text/rtf", StringComparison.Ordinal));
            read = EmailDocument.Load(written);
            Assert.Equal(original.Body.Text, read.Body.Text);
            Assert.Equal(original.Body.Html, read.Body.Html);
            Assert.Equal(files, read.Attachments.Count);
            Assert.Equal(original.Attachments.Select(Describe), read.Attachments.Select(Describe));
        }

        static string Describe(EmailAttachment attachment) => attachment.FileName + attachment.ContentId + attachment.IsInline + attachment.IsMimeRelated;
    }

    [Fact]
    public void EveryBodyKeepsItsOwnFormsAndResourcesWhenWrittenAgain() {
        const string eml = "Subject: Three bodies\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/html\r\n\r\n<p>One</p>\r\n" +
            "--x\r\nContent-Type: multipart/alternative; boundary=a\r\n\r\n--a\r\nContent-Type: text/plain\r\n\r\nTwo\r\n" +
            "--a\r\nContent-Type: text/rtf\r\n\r\n{\\rtf1 Two}\r\n--a--\r\n" +
            "--x\r\nContent-Type: multipart/related; boundary=r; type=\"text/html\"\r\n\r\n" +
            "--r\r\nContent-Type: text/html\r\n\r\n<img src=\"cid:dot@example.test\">\r\n" +
            "--r\r\nContent-Type: image/png\r\nContent-ID: <dot@example.test>\r\nContent-Transfer-Encoding: base64\r\n\r\nAAECAw==\r\n" +
            "--r--\r\n--x--\r\n";
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes(eml));

        byte[] written = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = false }).ToBytes(document);

        string output = Encoding.ASCII.GetString(written);
        int previous = -1;
        foreach (string part in new[] {
            "<p>One</p>", "Content-Type: text/plain", "Content-Type: text/rtf", "Content-Type: multipart/related", "cid:dot@example.test",
            "Content-Type: image/png"
        }) {
            int position = output.IndexOf(part, StringComparison.Ordinal);
            Assert.True(position > previous, part + " is missing or out of order:\r\n" + output);
            previous = position;
        }
        EmailDocument reopened = EmailDocument.Load(written);
        Assert.Equal(document.Body.Html, reopened.Body.Html);
        Assert.Equal(document.Body.Text, reopened.Body.Text);
        Assert.True(Assert.Single(reopened.Attachments).IsMimeRelated);
    }

    [Fact]
    public void BodiesKeepTheirPlacesWhenAnAttachmentIsRemoved() {
        string Image(string name) => "--x\r\nContent-Type: image/png; name=" + name + "\r\nContent-Disposition: attachment; filename=" + name + "\r\n\r\nPNG\r\n";
        string Text(string text) => "--x\r\nContent-Type: text/plain\r\n\r\n" + text + "\r\n";
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes("Subject: Places\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=x\r\n\r\n" + Text("First") + Image("one.png") + Text("Second") + Image("two.png") +
            Text("Third") + "--x--\r\n"));

        Assert.True(document.RemoveAttachment(document.Attachments[0]));
        string written = Encoding.ASCII.GetString(document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml }));

        Assert.DoesNotContain("one.png", written, StringComparison.Ordinal);
        Assert.Matches("(?s)First.*Second.*two\\.png.*Third", written);
    }

    [Fact]
    public void AddsTextInsideTheBodyElementAndNotWhereItsTagsAreOnlyText() {
        const string head = "<html><head><title><body></title><!-- <body> --><style>/* <body> */</style></head><body title=\"a > </body>\">";
        const string content = "<p>Between</p><!-- </body> --><script>var end = '</body>';</script>";
        string eml = "Subject: Pictures\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nBefore\r\n--x\r\nContent-Type: image/png; name=dot.png\r\n\r\nPNG\r\n" +
            "--x\r\nContent-Type: text/html\r\n\r\n" + head + content + "</body><!-- </body> --></html>\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nAfter\r\n--x--\r\n";

        string html = EmailDocument.Load(Encoding.ASCII.GetBytes(eml)).Body.Html!;

        Assert.Matches("^" + Regex.Escape(head) + "<div[^>]*>Before</div>" + Regex.Escape(content) +
            "<div[^>]*>After</div>" + Regex.Escape("</body><!-- </body> --></html>") + "$", html);
    }

    [Fact]
    public void OmitsOrdinaryCalendarAndVcardAttachmentContentWhenRequested() {
        const string eml = "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/calendar; name=invite.ics\r\n" +
            "Content-Disposition: attachment; filename=invite.ics\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR\r\n" +
            "--x\r\nContent-Type: text/vcard; name=person.vcf\r\n" +
            "Content-Disposition: attachment; filename=person.vcf\r\n\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\nEND:VCARD\r\n--x--\r\n";

        EmailDocument document = new EmailDocumentReader(new EmailLoadOptions { IncludeAttachmentContent = false })
            .ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal(OutlookItemKind.Message, document.OutlookItemKind);
        Assert.Equal(2, document.Attachments.Count);
        Assert.All(document.Attachments, attachment => {
            Assert.Null(attachment.Content);
            Assert.False(attachment.IsProjectedSemanticContent);
            Assert.True(attachment.Length > 0);
        });
    }

    [Fact]
    public void PreservesEmptyAddressGroupsThroughStoreTransportHeaders() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "To: undisclosed-recipients:;\r\nSubject: private list\r\n\r\nbody");
        EmailDocument source = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailDocument stored = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter(new EmailSaveOptions {
                LossPolicy = OfficeLossPolicy.Report
            }).ToBytes(source, EmailFileFormat.OutlookMsg)).Document;
        string regenerated = Encoding.UTF8.GetString(
            new EmailDocumentWriter(new EmailSaveOptions {
                LossPolicy = OfficeLossPolicy.Report
            }).ToBytes(stored, EmailFileFormat.Eml));

        Assert.Empty(stored.Recipients);
        Assert.Contains(stored.Headers, header => header.Name == "To" &&
            (header.RawValue ?? header.Value).Contains("undisclosed-recipients:;", StringComparison.Ordinal));
        Assert.Contains("To: undisclosed-recipients:;", regenerated, StringComparison.Ordinal);
    }

    [Fact]
    public void ParsesAddressGroupsAndIgnoresEmptyGroups() {
        const string eml = "To: undisclosed-recipients:; (no recipients), Team: Alice <alice@example.com>, " +
            "Bob <bob@example.com>;\r\n\r\nbody";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal(2, document.Recipients.Count);
        Assert.Equal("alice@example.com", document.Recipients[0].Address.Address);
        Assert.Equal("bob@example.com", document.Recipients[1].Address.Address);
    }

    [Theory]
    [InlineData("Team: alice, Bob <bob@example.test>;")]
    [InlineData("Team: alice, Bob <bob@example.test>")]
    public void AGroupMemberWithoutAnAddressIsNotJoinedToTheNextOne(string to) {
        EmailDocument document = new EmailDocumentReader()
            .ReadDocument(Encoding.ASCII.GetBytes("To: " + to + "\r\n\r\nbody")).Document;

        Assert.Equal(2, document.Recipients.Count);
        Assert.Equal("alice", document.Recipients[0].Address.Address);
        Assert.Equal("Bob", document.Recipients[1].Address.DisplayName);
        Assert.Equal("bob@example.test", document.Recipients[1].Address.Address);
    }

    [Fact]
    public void ReportsBrokenMultipartAsWarningButInvalidBase64AsError() {
        const string eml = "Subject: recovery\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: application/octet-stream\r\nContent-Transfer-Encoding: base64\r\n\r\n" +
            "not valid base64!\r\n";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_BASE64_INVALID" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_BOUNDARY_NOT_CLOSED" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
        Assert.True(result.HasErrors);
    }

    [Fact]
    public void ReportsMissingMultipartBoundaryAsAnError() {
        const string eml = "Subject: missing boundary\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "This body never contains the declared delimiter.\r\n";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.True(result.HasErrors);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_BOUNDARY_NOT_FOUND" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void DefaultsMultipartDigestChildrenToEmbeddedMessages() {
        const string eml = "Subject: digest\r\nContent-Type: multipart/digest; boundary=d\r\n\r\n" +
            "--d\r\n\r\nFrom: child@example.com\r\nSubject: Digest child\r\n\r\nchild body\r\n" +
            "--d--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        EmailAttachment attachment = Assert.Single(document.Attachments);
        Assert.Equal("message/rfc822", attachment.ContentType);
        Assert.Equal("Digest child", attachment.EmbeddedDocument!.Subject);
        Assert.Equal("child body", attachment.EmbeddedDocument.Body.Text!.Trim());
    }

    [Fact]
    public void RoundTripsSemanticAttachmentContentTypeParameters() {
        const string eml = "Subject: invite\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nbody\r\n" +
            "--x\r\nContent-Type: text/calendar; method=REQUEST; charset=utf-8; name=invite.ics\r\n" +
            "Content-Disposition: attachment; filename=invite.ics\r\n\r\nBEGIN:VCALENDAR\r\nEND:VCALENDAR\r\n" +
            "--x--\r\n";

        EmailDocument parsed = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;
        EmailAttachment attachment = Assert.Single(parsed.Attachments);
        byte[] rewritten = new EmailDocumentWriter().ToBytes(parsed);
        EmailAttachment roundTrip = Assert.Single(new EmailDocumentReader().ReadDocument(rewritten).Document.Attachments);

        Assert.Equal("REQUEST", attachment.ContentTypeParameters["method"]);
        Assert.Equal("utf-8", attachment.ContentTypeParameters["charset"]);
        Assert.False(attachment.ContentTypeParameters.ContainsKey("name"));
        Assert.Equal(attachment.ContentTypeParameters, roundTrip.ContentTypeParameters);
    }

    [Fact]
    public void PreservesCidMultipartResourcesAsInlineAttachments() {
        const string eml = "Subject: related multipart\r\nContent-Type: multipart/related; boundary=outer\r\n\r\n" +
            "--outer\r\nContent-Type: text/html\r\n\r\n<p>body</p>\r\n" +
            "--outer\r\nContent-Type: multipart/alternative; boundary=resource\r\nContent-ID: <resource>\r\n\r\n" +
            "--resource\r\nContent-Type: text/plain\r\n\r\nresource text\r\n" +
            "--resource\r\nContent-Type: text/html\r\n\r\n<p>resource</p>\r\n" +
            "--resource--\r\n--outer--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("<p>body</p>", document.Body.Html!.Trim());
        EmailAttachment attachment = Assert.Single(document.Attachments);
        Assert.Equal("multipart/alternative", attachment.ContentType);
        Assert.Equal("resource", attachment.ContentId);
        Assert.True(attachment.IsInline);
        Assert.Contains("resource text", Encoding.ASCII.GetString(Assert.IsType<byte[]>(attachment.Content)),
            StringComparison.Ordinal);
    }

    [Fact]
    public void UsesMultipartRelatedStartCidAsTheMessageBody() {
        const string eml = "Subject: related start\r\n" +
            "Content-Type: multipart/related; boundary=outer; start=\"<root>\"\r\n\r\n" +
            "--outer\r\nContent-Type: image/png\r\nContent-ID: <logo>\r\n\r\npng\r\n" +
            "--outer\r\nContent-Type: text/html; charset=utf-8\r\nContent-ID: <root>\r\n\r\n<p>root body</p>\r\n" +
            "--outer--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("<p>root body</p>", document.Body.Html!.Trim());
        EmailAttachment attachment = Assert.Single(document.Attachments);
        Assert.Equal("logo", attachment.ContentId);
    }

    [Fact]
    public void ReportsInvalidExtendedRelatedStartParameter() {
        const string eml = "Subject: invalid related start\r\n" +
            "Content-Type: multipart/related; boundary=outer; start*=utf-8''%C3%28\r\n\r\n" +
            "--outer\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<p>root</p>\r\n" +
            "--outer--\r\n";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_MIME_PARAMETER_EXTENDED_INVALID");
    }

    [Fact]
    public void ReportsMultipartRelatedRootTypeMismatch() {
        const string eml = "Subject: mismatched related type\r\n" +
            "Content-Type: multipart/related; boundary=outer; type=text/plain\r\n\r\n" +
            "--outer\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<p>root</p>\r\n" +
            "--outer--\r\n";

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml));

        Assert.Contains(result.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_MIME_RELATED_ROOT_TYPE_MISMATCH");
    }

    [Fact]
    public void UsesFirstRelatedPartAsBodyWhenStartIsAbsent() {
        const string eml = "Subject: default related root\r\nContent-Type: multipart/related; boundary=outer\r\n\r\n" +
            "--outer\r\nContent-Type: text/html; charset=utf-8\r\nContent-ID: <root>\r\n\r\n<p>default root</p>\r\n" +
            "--outer\r\nContent-Type: image/png\r\nContent-ID: <logo>\r\n\r\npng\r\n" +
            "--outer--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("<p>default root</p>", document.Body.Html!.Trim());
        Assert.Equal("logo", Assert.Single(document.Attachments).ContentId);
    }

    [Fact]
    public void RelatedRootLookaheadCountsNestedPartsAgainstTheMessageLimit() {
        static string NestedMixed(int depth, int id) {
            if (depth == 0) return "Content-Type: text/plain\r\n\r\nleaf\r\n";
            string boundary = $"branch-{depth}-{id}";
            return $"Content-Type: multipart/mixed; boundary={boundary}\r\n\r\n" +
                $"--{boundary}\r\n" + NestedMixed(depth - 1, id * 2) +
                $"--{boundary}\r\n" + NestedMixed(depth - 1, id * 2 + 1) +
                $"--{boundary}--\r\n";
        }

        string eml = "Subject: nested related root\r\nContent-Type: multipart/related; boundary=outer\r\n\r\n" +
            "--outer\r\n" + NestedMixed(5, 1) + "--outer--\r\n";
        byte[] data = Encoding.ASCII.GetBytes(eml);

        OfficeLimitExceededException failure = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions { MaxParts = 20 }).ReadDocument(data));
        Assert.Equal(nameof(EmailLoadOptions.MaxParts), failure.LimitName);
        new EmailDocumentReader(new EmailLoadOptions { MaxParts = 100 }).ReadDocument(data);
    }

    [Fact]
    public void KeepsRelatedTextWithContentLocationAsAnInlineAttachment() {
        const string eml = "Subject: related text resource\r\nContent-Type: multipart/related; boundary=outer\r\n\r\n" +
            "--outer\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<a href=\"caption.txt\">root</a>\r\n" +
            "--outer\r\nContent-Type: text/plain; charset=utf-8\r\nContent-Location: caption.txt\r\n\r\n" +
            "inline caption\r\n--outer--\r\n";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("<a href=\"caption.txt\">root</a>", document.Body.Html!.Trim());
        Assert.Null(document.Body.Text);
        EmailAttachment attachment = Assert.Single(document.Attachments);
        Assert.Equal("caption.txt", attachment.ContentLocation);
        Assert.True(attachment.IsInline);
        Assert.Equal("inline caption", Encoding.UTF8.GetString(Assert.IsType<byte[]>(attachment.Content)).Trim());

        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(document)).Document;
        EmailAttachment roundTripAttachment = Assert.Single(roundTrip.Attachments);
        Assert.Equal("caption.txt", roundTripAttachment.ContentLocation);
        Assert.True(roundTripAttachment.IsInline);
    }

    [Fact]
    public void DecodesFormatFlowedTextWithDelSpAndSpaceStuffing() {
        const string eml = "Content-Type: text/plain; charset=utf-8; format=flowed; delsp=yes\r\n\r\n" +
            "This is flow \r\ned.\r\n From space-stuffed\r\n>quoted \r\n>continuation\r\n-- \r\nsignature";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("This is flowed.\r\nFrom space-stuffed\r\n>quotedcontinuation\r\n-- \r\nsignature",
            document.Body.Text);
    }

    [Fact]
    public void KeepsFlowedJoinSpaceWhenDelSpIsNotEnabled() {
        const string eml = "Content-Type: text/plain; charset=utf-8; format=flowed\r\n\r\n" +
            "This is flow \r\ned.";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("This is flow ed.", document.Body.Text);
    }

    [Fact]
    public void RemovesFinalFlowedSpaceMarkerWhenDelSpIsEnabled() {
        const string eml = "Content-Type: text/plain; charset=utf-8; format=flowed; delsp=yes\r\n\r\n" +
            "https://example.com/ ";

        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(eml)).Document;

        Assert.Equal("https://example.com/", document.Body.Text);
    }

    [Fact]
    public void RecoversCharsetlessInvalidUtf8AsWindows1252() {
        byte[] headers = Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\nPrice: ");
        byte[] eml = new byte[headers.Length + 1];
        Buffer.BlockCopy(headers, 0, eml, 0, headers.Length);
        eml[eml.Length - 1] = 0xA3;

        EmailReadResult result = new EmailDocumentReader().ReadDocument(eml);

        Assert.Equal("Price: £", result.Document.Body.Text);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_CHARSET_GUESSED" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
    }

    [Fact]
    public void KeepsCharsetlessValidUtf8WithoutGuessing() {
        const string body = "Zażółć gęślą jaźń";
        byte[] headers = Encoding.ASCII.GetBytes("Content-Type: text/plain\r\n\r\n");
        byte[] bodyBytes = Encoding.UTF8.GetBytes(body);
        byte[] eml = new byte[headers.Length + bodyBytes.Length];
        Buffer.BlockCopy(headers, 0, eml, 0, headers.Length);
        Buffer.BlockCopy(bodyBytes, 0, eml, headers.Length, bodyBytes.Length);

        EmailReadResult result = new EmailDocumentReader().ReadDocument(eml);

        Assert.Equal(body, result.Document.Body.Text);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_MIME_CHARSET_GUESSED");
    }
}
