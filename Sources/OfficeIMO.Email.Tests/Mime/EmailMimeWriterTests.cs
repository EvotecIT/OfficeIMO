using OfficeIMO.Email;
using System.Text.RegularExpressions;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailMimeWriterTests {
    [Fact]
    public void DeterministicWriterRoundTripsEnvelopeBodiesAndAttachments() {
        EmailDocument document = EmailDocument.Create()
            .Format(EmailFileFormat.Eml)
            .Subject("Zażółć")
            .From(new EmailAddress("sender@example.com", "José"))
            .MessageId("stable@example.com")
            .Date(new DateTimeOffset(2026, 7, 10, 15, 0, 0, TimeSpan.FromHours(2)));
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("to@example.com", "Receiver")));
        document.Body.Text = "plain";
        document.Body.Html = "<strong>html</strong>";
        document.AddHeader(new EmailHeader("X-Correlation", "abc"));
        document.AddAttachment(new EmailAttachment {
            FileName = "dane-ą.bin",
            ContentType = "application/octet-stream",
            Content = new byte[] { 9, 8, 7 },
            Length = 3
        });

        EmailDocumentWriter writer = new EmailDocumentWriter();
        byte[] first = writer.ToBytes(document);
        byte[] second = writer.ToBytes(document);
        EmailReadResult parsed = new EmailDocumentReader().ReadDocument(first);

        Assert.Equal(first, second);
        Assert.Equal(document.Subject, parsed.Document.Subject);
        Assert.Equal(document.Body.Text, parsed.Document.Body.Text);
        Assert.Equal(document.Body.Html, parsed.Document.Body.Html);
        Assert.Equal(document.Attachments[0].FileName, parsed.Document.Attachments[0].FileName);
        Assert.Equal(document.Attachments[0].Content, parsed.Document.Attachments[0].Content);
        Assert.Equal("abc", parsed.Document.Headers.Single(header => header.Name == "X-Correlation").Value);
    }

    [Fact]
    public void PreservedSourceWritingIsExplicitAndVerbatim() {
        byte[] source = Encoding.ASCII.GetBytes("Subject: raw\n\nbody\n");
        EmailLoadOptions readerOptions = new EmailLoadOptions { PreserveRawSource = true };
        EmailDocument document = new EmailDocumentReader(readerOptions).ReadDocument(source).Document;
        EmailDocumentWriter writer = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = true });

        byte[] result = writer.ToBytes(document);

        Assert.Equal(source, result);
    }

    [Fact]
    public void PreservedSourceWritingRegeneratesAfterModelEdits() {
        byte[] source = Encoding.ASCII.GetBytes("Subject: original\r\n\r\noriginal body\r\n");
        EmailDocument document = new EmailDocumentReader(new EmailLoadOptions { PreserveRawSource = true })
            .ReadDocument(source).Document;
        document.Subject = "edited";
        document.Body.Text = "edited body";
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
            new EmailAddress("recipient@example.com")));
        document.AddAttachment(new EmailAttachment {
            FileName = "edited.txt",
            ContentType = "text/plain",
            Content = Encoding.UTF8.GetBytes("attachment edit"),
            Length = Encoding.UTF8.GetByteCount("attachment edit")
        });
        var writer = new EmailDocumentWriter(new EmailSaveOptions { PreserveRawSource = true });

        byte[] result = writer.ToBytes(document, EmailFileFormat.Eml, out EmailSaveReport writeResult);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(result).Document;

        Assert.False(writeResult.UsedPreservedSource);
        Assert.Contains(writeResult.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_RAW_SOURCE_SKIPPED_MODEL_CHANGED");
        Assert.Equal("edited", roundTrip.Subject);
        Assert.Equal("edited body", roundTrip.Body.Text!.Trim());
        Assert.Equal("recipient@example.com", Assert.Single(roundTrip.Recipients).Address.Address);
        Assert.Equal("edited.txt", Assert.Single(roundTrip.Attachments).FileName);
    }

    [Fact]
    public void PreservesUtf8AddressSpecsForInternationalizedEmail() {
        var document = EmailDocument.Create()
            .Format(EmailFileFormat.Eml)
            .From(new EmailAddress("josé@example.com"));
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
            new EmailAddress("δοκιμή@example.com")));
        document.Body.Text = "body";

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string eml = Encoding.UTF8.GetString(bytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Contains("From: josé@example.com", eml, StringComparison.Ordinal);
        Assert.Contains("To: δοκιμή@example.com", eml, StringComparison.Ordinal);
        Assert.Equal(document.From.Address, roundTrip.From!.Address);
        Assert.Equal(document.Recipients[0].Address.Address, Assert.Single(roundTrip.Recipients).Address.Address);
    }

    [Fact]
    public void WritesAndReadsEmbeddedMessages() {
        EmailDocument child = EmailDocument.Create().Format(EmailFileFormat.Eml).Subject("Child");
        child.Body.Text = "inside";
        EmailDocument parent = EmailDocument.Create().Format(EmailFileFormat.Eml).Subject("Parent");
        parent.Body.Text = "outside";
        parent.AddAttachment(new EmailAttachment {
            FileName = "child.eml",
            ContentType = "application/octet-stream",
            EmbeddedDocument = child
        });

        byte[] bytes = new EmailDocumentWriter().ToBytes(parent);
        EmailDocument parsed = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Contains("Content-Type: message/rfc822;", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
        Assert.Equal("Child", Assert.Single(parsed.Attachments).EmbeddedDocument!.Subject);
    }

    [Fact]
    public void AppliesConfiguredBase64LineLengthToTextBodies() {
        var document = EmailDocument.Create().Subject("line length");
        document.Body.Text = new string('\u0142', 120);

        byte[] bytes = new EmailDocumentWriter(new EmailSaveOptions { Base64LineLength = 20 })
            .ToBytes(document);
        string[] lines = Encoding.ASCII.GetString(bytes).Split(new[] { "\r\n" }, StringSplitOptions.None);
        int bodyStart = Array.IndexOf(lines, string.Empty) + 1;
        string[] payloadLines = lines.Skip(bodyStart).Where(line => line.Length > 0).ToArray();

        Assert.True(payloadLines.Length > 1);
        Assert.All(payloadLines, line => Assert.InRange(line.Length, 1, 20));
    }

    [Fact]
    public void WritesDefaultBase64AttachmentLinesAndRoundTripsPayload() {
        byte[] payload = Enumerable.Range(0, 4096).Select(index => (byte)(index * 31)).ToArray();
        var document = EmailDocument.Create().Subject("base64 attachment");
        document.Body.Text = "body";
        document.AddAttachment(new EmailAttachment {
            FileName = "payload.bin",
            ContentType = "application/octet-stream",
            Content = payload,
            Length = payload.Length
        });

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string[] lines = Encoding.ASCII.GetString(bytes).Split(new[] { "\r\n" }, StringSplitOptions.None);
        int encodingHeader = Array.LastIndexOf(lines, "Content-Transfer-Encoding: base64");
        string[] payloadLines = lines.Skip(encodingHeader + 2).TakeWhile(line => !line.StartsWith("--", StringComparison.Ordinal))
            .Where(line => line.Length > 0).ToArray();
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.NotEmpty(payloadLines);
        Assert.All(payloadLines, line => Assert.InRange(line.Length, 1, 76));
        Assert.Equal(payload, Assert.Single(roundTrip.Attachments).Content);
    }

    [Fact]
    public void QuotesAddressSpecialsAndPreventsMessageIdHeaderInjection() {
        var document = EmailDocument.Create()
            .From(new EmailAddress("john@example.com", "Doe, John"))
            .MessageId("safe@example.com\r\nX-Injected: yes");
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
            new EmailAddress("jane@example.com", "Doe, Jane")));
        document.AddAttachment(new EmailAttachment {
            FileName = "logo.png",
            ContentType = "image/png",
            ContentId = "logo>\r\nX-Attachment-Injected: yes",
            Content = new byte[] { 1 },
            Length = 1,
            IsInline = true
        });
        document.Body.Text = "body";

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string eml = Encoding.ASCII.GetString(bytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Contains("From: \"Doe, John\" <john@example.com>\r\n", eml, StringComparison.Ordinal);
        Assert.Contains("To: \"Doe, Jane\" <jane@example.com>\r\n", eml, StringComparison.Ordinal);
        Assert.DoesNotContain("\r\nX-Injected:", eml, StringComparison.Ordinal);
        Assert.DoesNotContain("\r\nX-Attachment-Injected:", eml, StringComparison.Ordinal);
        Assert.Equal("Doe, John", roundTrip.From!.DisplayName);
        Assert.Equal("Doe, Jane", Assert.Single(roundTrip.Recipients).Address.DisplayName);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    public void ADamagedHeaderNameDoesNotBecomeAnotherHeader(EmailFileFormat format) {
        EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes(
            "To: a@example.com\r\n\u007fSubject: other\r\nFr om: b@example.com\r\nX_Kept.Name: value\r\n\r\ntext"));

        EmailDocument copy = EmailDocument.Load(document.ToBytes(new EmailSaveOptions { Format = format }));

        Assert.True(string.IsNullOrEmpty(copy.Subject), copy.Subject);
        Assert.Null(copy.From?.Address);
        Assert.Contains(copy.Headers, header => header.Name == "X_Kept.Name" && header.Value == "value");
    }

    [Fact]
    public void FoldsLongInternationalHeadersIntoCompliantEncodedWords() {
        string subject = string.Concat(Enumerable.Repeat("日本語の長い件名", 12));
        var document = EmailDocument.Create().Subject(subject);
        document.RecipientList.Add(new EmailRecipient(EmailRecipientKind.To,
            new EmailAddress("long-local-part-of-an-address@department.example.test", "Żółta łódź i długie nazwisko")));
        document.Body.Text = "body";

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string eml = Encoding.ASCII.GetString(bytes);
        MatchCollection words = Regex.Matches(eml, @"=\?utf-8\?B\?[^?]*\?=",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        EmailReadResult result = new EmailDocumentReader().ReadDocument(bytes);

        Assert.True(words.Count > 1);
        Assert.All(words.Cast<Match>(), word => Assert.InRange(word.Value.Length, 1, 75));
        // RFC 2047 section 2 limits the whole line, and not only the word.
        Assert.All(eml.Split(new[] { "\r\n" }, StringSplitOptions.None), line => Assert.InRange(line.Length, 0, 76));
        Assert.Contains("\r\n =?utf-8?B?", eml, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(subject, result.Document.Subject);
    }

    [Fact]
    public void FoldsLongAsciiHeadersWithoutChangingTheirValues() {
        string subject = new string('a', 1200);
        var document = EmailDocument.Create().Subject(subject);
        document.Body.Text = "body";

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string eml = Encoding.ASCII.GetString(bytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.All(eml.Split(new[] { "\r\n" }, StringSplitOptions.None),
            line => Assert.InRange(line.Length, 0, 998));
        Assert.Contains("Subject: =?utf-8?B?", eml, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(subject, roundTrip.Subject);
    }

    [Fact]
    public void PreservesRetainedStructuredHeaderSyntaxWithoutEncodedWords() {
        const string received = "from relay.example.test by destination.example.test with ESMTPS id 1234567890 for <reader@example.test>; Fri, 10 Jul 2026 12:30:00 +0000";
        const string signature = "v=1; a=rsa-sha256; d=example.test; s=mail; h=from:to:subject:date:message-id; bh=YWJjZGVmZ2hpamtsbW5vcA==; b=cXdlcnR5dWlvcGFzZGZnaGprbA==";
        var document = EmailDocument.Create().Subject("structured headers");
        document.Body.Text = "body";
        document.AddHeader(new EmailHeader("Received", received, received));
        document.AddHeader(new EmailHeader("DKIM-Signature", signature, signature));

        byte[] bytes = new EmailDocumentWriter(new EmailSaveOptions {
            SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup
        }).ToBytes(document);
        string eml = Encoding.ASCII.GetString(bytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.DoesNotContain("Received: =?utf-8?", eml, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("DKIM-Signature: =?utf-8?", eml, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("\r\n ", eml, StringComparison.Ordinal);
        Assert.Equal(received, roundTrip.Headers.Single(header => header.Name == "Received").RawValue);
        Assert.Equal(signature, roundTrip.Headers.Single(header => header.Name == "DKIM-Signature").RawValue);
    }

    [Theory]
    [InlineData("List-Unsubscribe", "<https://news.example.test/unsubscribe?user=0123456789abcdef0123456789abcdef>, <mailto:leave@example.test>")]
    [InlineData("X-Report-Id", "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef")]
    [InlineData("Comments", "A long remark that  keeps two spaces, and is folded at a single one when the line becomes too long")]
    [InlineData("Resent-To", "Zo\u00eb <zoe@example.test>, Bob <bob@example.test>")]
    [InlineData("List-Id", "Zo\u00eb <news.example.test>")]
    [InlineData("Return-Path", "<jos\u00e9@example.test>")]
    [InlineData("Resent-Sender", "<jos\u00e9@example.test>")]
    public void AddedHeadersKeepTheirSyntax(string name, string value) {
        var document = EmailDocument.Create().Subject("s");
        document.AddHeader(name, value);

        byte[] bytes = document.ToBytes();
        string field = Regex.Match(Encoding.UTF8.GetString(bytes), "^" + name + ": [^\r]*(\r\n [^\r]*)*", RegexOptions.Multiline).Value;

        // Encoded words are allowed for the names in an address list, but not for its structure or in an identifier.
        Assert.Equal(Regex.Replace(value, "<[^>]*>", "").Any(character => character > 126), field.Contains("=?", StringComparison.Ordinal));
        foreach (Match special in Regex.Matches(value, "<[^>]*>")) Assert.Contains(special.Value, field, StringComparison.Ordinal);
        Assert.Equal(value, EmailDocument.Load(bytes).Headers.Single(header => header.Name == name).Value);
    }

    [Theory]
    [InlineData("=?utf-8?B?SGVsbG8=?=")]
    [InlineData("0123456789 0123456789 0123456789 0123456789 0123456789 0123456789 0123456789 =?utf-8?B?SGVsbG8=?=")]
    public void TextThatLooksLikeAnEncodedWordIsNotDecoded(string text) {
        var document = EmailDocument.Create().Subject(text);
        document.AddHeader("Comments", text);
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("a@example.test", text)));
        document.AddAttachment(new EmailAttachment { FileName = text, Content = new byte[] { 1 }, Length = 1 });

        using EmailDocument reloaded = EmailDocument.Load(document.ToBytes());

        Assert.Equal(new[] { text, text, text, text }, new[] { reloaded.Subject, reloaded.Recipients[0].Address.DisplayName,
            reloaded.Attachments[0].FileName, reloaded.Headers.Single(header => header.Name == "Comments").Value });
    }

    [Theory]
    [InlineData("List-Unsubscribe", "<https://example.test/", 'a', 500, false)]
    [InlineData("List-Unsubscribe", "<https://example.test/", 'a', 1000, true)]
    // The limit counts bytes, and each of these letters has three.
    [InlineData("Authentication-Results", "mx.example.test; none (", '\u754c', 300, false)]
    [InlineData("Authentication-Results", "mx.example.test; none (", '\u754c', 400, true)]
    public void AValueThatCannotBeFoldedIsReported(string name, string start, char letter, int length, bool reported) {
        var document = EmailDocument.Create().Subject("s");
        document.AddHeader(name, start + new string(letter, length) + (name == "List-Unsubscribe" ? ">, <mailto:" + new string('b', 500) + "@example.test>" : ")"));

        new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml, out EmailSaveReport report);

        Assert.Equal(reported, report.NativeDiagnostics.Any(item => item.Code == "EMAIL_HEADER_LINE_TOO_LONG"));
    }

    [Theory]
    [InlineData(EmailRecipientKind.To, false, "a@example.test, b@example.test", true)]
    [InlineData(EmailRecipientKind.Bcc, true, "a@example.test, b@example.test", true)]
    [InlineData(EmailRecipientKind.Bcc, false, "a@example.test, b@example.test", false)]
    [InlineData(EmailRecipientKind.To, false, "undisclosed-recipients:;", false)]
    // A quotation mark or an escaped parenthesis in a comment is only a character.
    [InlineData(EmailRecipientKind.To, false, "v@example.test (6\" screen)", false)]
    [InlineData(EmailRecipientKind.To, false, "v@example.test (a \\) b)", false)]
    [InlineData(EmailRecipientKind.To, false, "v@example.test (\"), evil@example.test (\")", true)]
    [InlineData(EmailRecipientKind.To, false, "v@example.test (\\), evil@example.test", true)]
    public void OnlyWrittenAddressesAreReported(EmailRecipientKind kind, bool includeBcc, string raw, bool reported) {
        var document = EmailDocument.Create().Subject("s");
        document.AddRecipient(new EmailRecipient(kind, new EmailAddress(null, null, raw)));

        byte[] bytes = new EmailDocumentWriter(new EmailSaveOptions { IncludeBccHeader = includeBcc }).ToBytes(document,
            EmailFileFormat.Eml, out EmailSaveReport report);

        string quoted = "\"" + raw.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
        Assert.Equal(reported, Encoding.ASCII.GetString(bytes).Contains(": " + quoted + "\r\n", StringComparison.Ordinal));
        if (raw.StartsWith("v@", StringComparison.Ordinal)) {
            Assert.Equal(!reported, Assert.Single(EmailDocument.Load(bytes).Recipients).Address.Address == "v@example.test");
        }
        Assert.Equal(reported ? OfficeDiagnosticSeverity.Warning : (OfficeDiagnosticSeverity?)null,
            report.NativeDiagnostics.SingleOrDefault(item => item.Code == "EMAIL_ADDRESS_SYNTAX_INVALID")?.Severity);
    }

    [Theory]
    [InlineData("v@example.test, evil@example.test", null, "\"v@example.test, evil\"@example.test", OfficeDiagnosticSeverity.Warning)]
    [InlineData("v@example.test>, <evil@example.test", "V", "V <\"v@example.test>, <evil\"@example.test>", OfficeDiagnosticSeverity.Warning)]
    [InlineData("v@example.test (", null, "\"v@example.test (\"", OfficeDiagnosticSeverity.Warning)]
    [InlineData(null, "Only Name", "Only Name:;", OfficeDiagnosticSeverity.Information)]
    [InlineData("V <v@example.test>", null, "V <v@example.test>", null)]
    [InlineData("\"a, b\"@example.test", null, "\"a, b\"@example.test", null)]
    [InlineData("v\0\u0001@example.test", null, "v@example.test", null)]
    [InlineData("/O=EXAMPLE/CN=ROOM (NORTH)", "Room", "Room </O=EXAMPLE/CN=ROOM (NORTH)>", null)]
    public void OneAddressNeverAddsRecipients(string? address, string? name, string expected, OfficeDiagnosticSeverity? reported) {
        var document = EmailDocument.Create().Subject("s");
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress(address, name)));
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("last@example.test")));

        byte[] bytes = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml, out EmailSaveReport report);

        Assert.Contains("To: " + expected + ",\r\n last@example.test\r\n", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
        Assert.Equal(address == null ? 1 : 2, EmailDocument.Load(bytes).Recipients.Count);
        Assert.Equal(reported, report.NativeDiagnostics.SingleOrDefault(item => item.Code == "EMAIL_ADDRESS_SYNTAX_INVALID")?.Severity);
    }

    [Theory]
    [InlineData("text/csv; charset=windows-1250", "r.csv", "text/csv; charset=\"windows-1250\"; name=\"r.csv\"")]
    [InlineData(null, "r.PDF", "application/pdf; name=\"r.PDF\"")]
    [InlineData("", "r.doc", "application/msword; name=\"r.doc\"")]
    [InlineData("not a type", "r.unknown", "application/octet-stream; name=\"r.unknown\"")]
    public void AttachmentsAreWrittenWithAValidContentType(string? contentType, string fileName, string expected) {
        var document = EmailDocument.Create().Subject("s");
        document.AddAttachment(new EmailAttachment { FileName = fileName, ContentType = contentType, Content = new byte[] { 0xB9 }, Length = 1 });

        Assert.Contains("\r\nContent-Type: " + expected + "\r\n", Encoding.ASCII.GetString(document.ToBytes()), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Subject: Inner\n\nHello", "message/rfc822", "7bit", "Subject: Inner\r\n\r\nHello")]
    [InlineData("Subject: Inner\r\n\r\nZo\u00eb\r\n", "message/rfc822", "8bit", "Subject: Inner\r\n\r\nZo\u00eb\r\n")]
    [InlineData("Subject: Inner\r\n\r\nbinary\0", "application/octet-stream", "base64", null)]
    public void AttachedMessageBytesAreNeverEncodedAsAMessage(string content, string contentType, string encoding, string? stored) {
        byte[] bytes = Encoding.UTF8.GetBytes(content);
        var document = EmailDocument.Create().Subject("Outer");
        document.Body.Text = "body";
        document.AddAttachment(new EmailAttachment { FileName = "inner.eml", ContentType = "message/rfc822", Content = bytes, Length = bytes.Length });

        byte[] written = document.ToBytes();

        // RFC 2046 section 5.2.1 allows only 7bit, 8bit and binary for message/rfc822.
        Assert.Contains("Content-Type: " + contentType + "; name=\"inner.eml\"\r\nContent-Disposition: attachment; filename=\"inner.eml\"\r\n" +
            "Content-Transfer-Encoding: " + encoding + "\r\n\r\n" + (stored ?? Convert.ToBase64String(bytes)) + "\r\n--",
            Encoding.UTF8.GetString(written), StringComparison.Ordinal);
        using EmailDocument reloaded = EmailDocument.Load(written);
        EmailAttachment attachment = Assert.Single(reloaded.Attachments);
        if (stored == null) Assert.Equal(bytes, attachment.Content);
        else Assert.Equal("Inner", attachment.EmbeddedDocument!.Subject);
    }

    [Fact]
    public void AttachmentDatesDescriptionAndLanguageSurviveARewrite() {
        const string headers = "Content-Disposition: attachment; filename=\"scan.jpg\";\r\n creation-date=\"Mon, 02 Mar 2026 10:00:00 +0100\";\r\n" +
            " modification-date=\"Tue, 03 Mar 2026 11:00:00 +0000\"\r\nContent-Description: Signed page\r\nContent-Language: pl\r\n";
        using EmailDocument document = EmailDocument.Load(Encoding.ASCII.GetBytes("Subject: s\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: image/jpeg\r\n" + headers + "\r\ndata\r\n--x--\r\n"));
        document.Subject = "Changed";

        Assert.Equal(new DateTimeOffset(2026, 3, 2, 10, 0, 0, TimeSpan.FromHours(1)), document.Attachments[0].CreatedDate);
        Assert.Equal(new DateTimeOffset(2026, 3, 3, 11, 0, 0, TimeSpan.Zero), document.Attachments[0].ModifiedDate);
        Assert.Contains(headers, Encoding.ASCII.GetString(document.ToBytes()), StringComparison.Ordinal);
    }

    [Fact]
    public void FoldsLongRecipientListsWithoutChangingRecipients() {
        var document = EmailDocument.Create().Subject("recipient folding");
        document.Body.Text = "body";
        for (int index = 0; index < 24; index++) {
            document.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
                new EmailAddress(string.Concat("recipient", index, "@example.com"),
                    string.Concat(new string('A', 90), index))));
        }

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string eml = Encoding.ASCII.GetString(bytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.All(eml.Split(new[] { "\r\n" }, StringSplitOptions.None),
            line => Assert.InRange(line.Length, 0, 998));
        Assert.Contains("\r\n =?utf-8?B?", eml, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(document.Recipients.Count, roundTrip.Recipients.Count);
        Assert.Equal(document.Recipients.Select(recipient => recipient.Address.DisplayName),
            roundTrip.Recipients.Select(recipient => recipient.Address.DisplayName));
    }

    [Fact]
    public void FoldsLongUnicodeFileNamesIntoRfc2231Continuations() {
        string fileName = string.Concat(Enumerable.Repeat("資料-zażółć-", 40), "report.bin");
        var document = EmailDocument.Create().Subject("filename continuations");
        document.Body.Text = "body";
        document.AddAttachment(new EmailAttachment {
            FileName = fileName,
            ContentType = "application/octet-stream",
            Content = new byte[] { 1, 2, 3 },
            Length = 3
        });

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string eml = Encoding.ASCII.GetString(bytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Contains("filename*0*=utf-8''", eml, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("filename*1*=", eml, StringComparison.OrdinalIgnoreCase);
        Assert.All(eml.Split(new[] { "\r\n" }, StringSplitOptions.None),
            line => Assert.InRange(line.Length, 0, 998));
        Assert.Equal(fileName, Assert.Single(roundTrip.Attachments).FileName);
    }

    [Fact]
    public void EmitsRetainedMapiThreadingMetadataWhenTransportHeadersAreAbsent() {
        var source = EmailDocument.Create().Subject("thread metadata");
        source.Body.Text = "body";
        source.MessageMetadata.InternetReferences = "<root@example.test> <parent@example.test>";
        source.MessageMetadata.InReplyToId = "<parent@example.test>";
        byte[] msg = new EmailDocumentWriter(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report
        }).ToBytes(source, EmailFileFormat.OutlookMsg);
        EmailDocument retained = new EmailDocumentReader().ReadDocument(msg).Document;

        byte[] emlBytes = new EmailDocumentWriter(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report
        }).ToBytes(retained, EmailFileFormat.Eml);
        string eml = Encoding.ASCII.GetString(emlBytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(emlBytes).Document;

        Assert.Contains("References: <root@example.test> <parent@example.test>\r\n", eml,
            StringComparison.Ordinal);
        Assert.Contains("In-Reply-To: <parent@example.test>\r\n", eml, StringComparison.Ordinal);
        Assert.Contains(roundTrip.Headers, header => header.Name == "References" &&
            header.Value == "<root@example.test> <parent@example.test>");
    }

    [Fact]
    public void GroupsReferencedCidResourcesInsideMultipartRelated() {
        var document = EmailDocument.Create().Subject("related resources");
        document.Body.Html = "<html><img src=\"cid:logo\"></html>";
        document.AddAttachment(new EmailAttachment {
            FileName = "logo.png",
            ContentType = "image/png",
            ContentId = "logo",
            IsInline = true,
            Content = new byte[] { 1, 2 },
            Length = 2
        });
        document.AddAttachment(new EmailAttachment {
            FileName = "notes.txt",
            ContentType = "text/plain",
            Content = Encoding.UTF8.GetBytes("notes"),
            Length = 5
        });

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string eml = Encoding.ASCII.GetString(bytes);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document;

        Assert.Contains("Content-Type: multipart/mixed", eml, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Content-Type: multipart/related", eml, StringComparison.OrdinalIgnoreCase);
        Assert.True(eml.IndexOf("multipart/related", StringComparison.OrdinalIgnoreCase) <
            eml.IndexOf("Content-ID: <logo>", StringComparison.OrdinalIgnoreCase));
        Assert.Equal(document.Body.Html, roundTrip.Body.Html);
        Assert.Contains(roundTrip.Attachments, attachment => attachment.ContentId == "logo" && attachment.IsInline);
        Assert.Contains(roundTrip.Attachments, attachment => attachment.FileName == "notes.txt");
    }

    [Fact]
    public void GroupsOnlyTheExactPercentDecodedCidResource() {
        var document = EmailDocument.Create().Subject("exact related resource");
        document.Body.Html = "<html><img src=\"cid:logo%40example.com\"></html>";
        document.AddAttachment(new EmailAttachment {
            FileName = "exact.png",
            ContentType = "image/png",
            ContentId = "logo@example.com",
            IsInline = true,
            Content = new byte[] { 1 },
            Length = 1
        });
        document.AddAttachment(new EmailAttachment {
            FileName = "prefix.png",
            ContentType = "image/png",
            ContentId = "logo",
            IsInline = true,
            Content = new byte[] { 2 },
            Length = 1
        });

        string eml = Encoding.ASCII.GetString(new EmailDocumentWriter().ToBytes(document));
        int relatedHeader = eml.IndexOf("multipart/related; boundary=\"", StringComparison.OrdinalIgnoreCase);
        Assert.True(relatedHeader >= 0);
        int boundaryStart = relatedHeader + "multipart/related; boundary=\"".Length;
        int boundaryEnd = eml.IndexOf('"', boundaryStart);
        string closingBoundary = string.Concat("--", eml.Substring(boundaryStart, boundaryEnd - boundaryStart), "--");
        int relatedEnd = eml.IndexOf(closingBoundary, boundaryEnd, StringComparison.Ordinal);
        int exactId = eml.IndexOf("Content-ID: <logo@example.com>", StringComparison.OrdinalIgnoreCase);
        int prefixId = eml.IndexOf("Content-ID: <logo>", StringComparison.OrdinalIgnoreCase);

        Assert.InRange(exactId, relatedHeader, relatedEnd);
        Assert.True(prefixId > relatedEnd);
    }

    [Fact]
    public void GroupsReferencedContentLocationResourcesInsideMultipartRelated() {
        var document = EmailDocument.Create().Subject("location related resource");
        document.Body.Html = "<picture><source srcset=\"image001.png 1x, image002.png 2x\"></picture>";
        document.AddAttachment(new EmailAttachment {
            FileName = "image001.png",
            ContentType = "image/png",
            ContentLocation = "image001.png",
            IsInline = true,
            Content = new byte[] { 1 },
            Length = 1
        });
        document.AddAttachment(new EmailAttachment {
            FileName = "unreferenced.png",
            ContentType = "image/png",
            ContentLocation = "image001.png.bak",
            IsInline = true,
            Content = new byte[] { 2 },
            Length = 1
        });

        byte[] bytes = new EmailDocumentWriter().ToBytes(document);
        string eml = Encoding.ASCII.GetString(bytes);
        int relatedHeader = eml.IndexOf("multipart/related; boundary=\"", StringComparison.OrdinalIgnoreCase);
        Assert.True(relatedHeader >= 0);
        int boundaryStart = relatedHeader + "multipart/related; boundary=\"".Length;
        int boundaryEnd = eml.IndexOf('"', boundaryStart);
        string closingBoundary = string.Concat("--", eml.Substring(boundaryStart, boundaryEnd - boundaryStart), "--");
        int relatedEnd = eml.IndexOf(closingBoundary, boundaryEnd, StringComparison.Ordinal);
        int referenced = eml.IndexOf("Content-Location: image001.png\r\n", StringComparison.OrdinalIgnoreCase);
        int unreferenced = eml.IndexOf("Content-Location: image001.png.bak\r\n", StringComparison.OrdinalIgnoreCase);

        Assert.InRange(referenced, relatedHeader, relatedEnd);
        Assert.True(unreferenced > relatedEnd);
        EmailAttachment roundTrip = new EmailDocumentReader().ReadDocument(bytes).Document.Attachments
            .Single(attachment => attachment.ContentLocation == "image001.png");
        Assert.True(roundTrip.IsInline);
    }

    [Theory]
    [InlineData("iso-8859-1")]
    [InlineData("latin1")]
    [InlineData("Latin-1")]
    public void BytesOfARichTextPartStayTheSameWhateverItsCharsetIsCalled(string charset) {
        byte[] rtf = Encoding.ASCII.GetBytes("{\\rtf1\\ansicpg1250 ").Concat(new byte[] { 0x80, 0x9C, 0xE9, (byte)'}' }).ToArray();
        byte[] source = Encoding.ASCII.GetBytes("Subject: RTF\r\nMIME-Version: 1.0\r\nContent-Type: text/rtf; charset=" + charset +
            "\r\nContent-Transfer-Encoding: base64\r\n\r\n" + Convert.ToBase64String(rtf) + "\r\n");

        EmailDocument read = EmailDocument.Load(source);
        EmailDocument reopened = EmailDocument.Load(read.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml, PreserveRawSource = false }));

        Assert.Equal(rtf, read.Body.Rtf!.Select(character => (byte)character));
        Assert.Equal(read.Body.Rtf, reopened.Body.Rtf);
    }

    [Fact]
    public void WritesRtfOnlyBodyAsAPreservedMimeAlternative() {
        string rtf = string.Concat("{\\rtf1\\ansi RTF-only body ", (char)0xE9, "\\par}");
        var document = EmailDocument.Create().Subject("RTF body");
        document.Body.Rtf = rtf;

        byte[] bytes = new EmailDocumentWriter().ToBytes(
            document, EmailFileFormat.Eml, out EmailSaveReport writeResult);
        EmailReadResult readResult = new EmailDocumentReader().ReadDocument(bytes);

        Assert.Contains("Content-Type: text/rtf; charset=iso-8859-1\r\n", Encoding.ASCII.GetString(bytes),
            StringComparison.Ordinal);
        Assert.False(writeResult.HasErrors);
        Assert.Equal(rtf, readResult.Document.Body.Rtf);
        // Many mail programs show nothing for a message that has only RTF.
        Assert.Equal("RTF-only body \u00e9", readResult.Document.Body.Text!.Trim());
        Assert.Null(document.Body.Text);
    }

    [Fact]
    public void WritesDateHeadersWithRfcNumericTimeZones() {
        var document = EmailDocument.Create()
            .Date(new DateTimeOffset(2026, 7, 10, 15, 0, 0, TimeSpan.FromMinutes(150)));
        document.Body.Text = "body";

        string eml = Encoding.ASCII.GetString(new EmailDocumentWriter().ToBytes(document));

        Assert.Contains("Date: Fri, 10 Jul 2026 15:00:00 +0230\r\n", eml, StringComparison.Ordinal);
        Assert.DoesNotContain("+02:30", eml, StringComparison.Ordinal);
    }

    [Fact]
    public void ANewMessageIsDatedAndAReceivedOneIsNot() {
        DateTimeOffset before = DateTimeOffset.UtcNow.AddSeconds(-2);
        EmailDocument composed = EmailDocument.Create().Subject("New");
        EmailDocument received = EmailDocument.Load(Encoding.ASCII.GetBytes("Subject: Undated\r\n\r\nText\r\n"));
        received.Subject = "Changed";

        Assert.InRange(Reopen(composed).Date!.Value, before, DateTimeOffset.UtcNow.AddSeconds(2));
        Assert.Null(Reopen(received).Date);

        static EmailDocument Reopen(EmailDocument document) => EmailDocument.Load(document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml }));
    }

    [Theory]
    [InlineData("Plain line\r\n\r\n.\r\n--dashes = 2\r\n", "7bit")]
    [InlineData("Trailing space \r\n\tTab\t\r\nZa\u017c\u00f3\u0142\u0107 and a lot more ordinary text around it\r\n", "quoted-printable")]
    [InlineData("See below\r\nFrom here on\r\n>From there\r\n", "quoted-printable")]
    [InlineData("Bare\nfeeds\nonly", "quoted-printable")]
    [InlineData("\u65e5\u672c\u8a9e\u306e\u672c\u6587", "base64")]
    public void BodyTextStaysReadableOnTheWireAndExact(string text, string encoding) {
        var document = EmailDocument.Create().Subject("Text");
        document.Body.Text = text;

        byte[] bytes = document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml });

        Assert.Contains("Content-Transfer-Encoding: " + encoding + "\r\n", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
        Assert.Equal(text, EmailDocument.Load(bytes).Body.Text);
    }

    [Fact]
    public void ALongRunOfQuotationMarksNeverLooksLikeAMailboxSeparator() {
        var document = EmailDocument.Create().Subject("Quoted");
        document.Body.Text = new string('>', 4_000_000) + "From here on";

        byte[] bytes = document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml });

        string eml = Encoding.ASCII.GetString(bytes);
        Assert.DoesNotContain(eml.Split('\n'), line => line.TrimStart('>').StartsWith("From ", StringComparison.Ordinal));
        Assert.Equal(document.Body.Text, EmailDocument.Load(bytes).Body.Text);
    }

    [Theory]
    [InlineData("attachment", "<p>Text</p>", false)]
    [InlineData("attachment", "<img src=\"cid:part@example.test\">", false)]
    [InlineData("inline", "<p>Text</p>", true)]
    [InlineData(null, "<img src=\"cid:part@example.test\">", true)]
    [InlineData(null, "<img src=\"cid:part/1@example.test\">", true, "part/1@example.test")]
    [InlineData(null, "<p>Text</p>", false)]
    public void AContentIdAloneDoesNotMakeAFileInline(string? disposition, string html, bool inline, string contentId = "part@example.test") {
        string eml = "Subject: Files\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/html\r\n\r\n" + html + "\r\n--x\r\nContent-Type: image/png; name=scan.png\r\n" +
            "Content-ID: <" + contentId + ">\r\n" + (disposition == null ? "" : "Content-Disposition: " + disposition + "; filename=scan.png\r\n") +
            "\r\nPNG\r\n--x--\r\n";
        EmailDocument read = EmailDocument.Load(Encoding.ASCII.GetBytes(eml));

        foreach (EmailDocument document in new[] {
            read, Reopen(EmailFileFormat.OutlookMsg), Reopen(EmailFileFormat.Tnef), Reopen(EmailFileFormat.Eml)
        }) {
            EmailAttachment attachment = Assert.Single(document.Attachments);
            Assert.Equal(inline, attachment.IsInline);
            Assert.Equal(contentId, attachment.ContentId);
            if (!inline) Assert.False(attachment.IsHidden);
        }

        EmailDocument Reopen(EmailFileFormat format) =>
            EmailDocument.Load(read.ToBytes(new EmailSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report }));
    }

    [Fact]
    public void RoundTripsQuotedPairsInDisplayNames() {
        const string displayName = "John \\\"JD\\\" \\\\ Smith";
        var document = EmailDocument.Create()
            .From(new EmailAddress("john@example.com", displayName));
        document.Body.Text = "body";

        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(document)).Document;

        Assert.Equal(displayName, roundTrip.From!.DisplayName);
    }

    [Theory]
    [InlineData("From", "(undisclosed)")]
    [InlineData("Sender", "Broken <")]
    public void RetainsUnparsedScalarAddressHeaders(string name, string value) {
        byte[] source = Encoding.ASCII.GetBytes(name + ": " + value + "\r\nSubject: retained\r\n\r\nbody\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(source).Document;

        byte[] rewritten = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml);
        string eml = Encoding.ASCII.GetString(rewritten);

        Assert.Contains(name + ": " + value + "\r\n", eml, StringComparison.Ordinal);
    }

    [Fact]
    public void RetainsEachUnparsedRecipientHeaderIndependently() {
        byte[] source = Encoding.ASCII.GetBytes(
            "To: (undisclosed)\r\nCc: Valid <valid@example.com>\r\nSubject: retained\r\n\r\nbody\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(source).Document;

        string eml = Encoding.ASCII.GetString(
            new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml));

        Assert.Contains("To: (undisclosed)\r\n", eml, StringComparison.Ordinal);
        Assert.Contains("Cc: Valid <valid@example.com>\r\n", eml, StringComparison.Ordinal);
    }

    [Fact]
    public void PreservesUnrepresentedRetainedRecipientAlongsideStructuredRecipients() {
        var document = EmailDocument.Create().Subject("retained");
        document.Body.Text = "body";
        document.AddHeader(new EmailHeader("To", "Header Only <header@example.com>"));
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.Cc,
            new EmailAddress("cc@example.com", "Structured")));

        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(document, EmailFileFormat.OutlookMsg)).Document;

        Assert.Contains(roundTrip.Recipients, recipient => recipient.Kind == EmailRecipientKind.To &&
            recipient.Address.Address == "header@example.com");
        Assert.Contains(roundTrip.Recipients, recipient => recipient.Kind == EmailRecipientKind.Cc &&
            recipient.Address.Address == "cc@example.com");
    }
}
