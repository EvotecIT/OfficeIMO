using System.Globalization;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstMimeSourceFidelityTests {
    private const string Message =
        "From: Sender <sender@example.test>\r\nTo: recipient@example.test, Second <second@example.test>\r\n" +
        "Subject: Plain\r\nDate: Sat, 01 Jan 2022 00:00:01 +0100\r\nMessage-ID: <plain@example.test>\r\n" +
        "X-Custom: kept\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nBody\r\n";

    private static readonly byte[] Png = System.Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    private static readonly string InlineImageMessage =
        "From: Sender <sender@example.test>\r\nTo: Anna <anna@example.test>\r\nSubject: Picture\r\n" +
        "Date: Sat, 01 Jan 2022 00:00:01 +0100\r\nMIME-Version: 1.0\r\n" +
        "Content-Type: multipart/related; boundary=\"rel\"; type=\"multipart/alternative\"\r\n\r\n" +
        "--rel\r\nContent-Type: multipart/alternative; boundary=\"alt\"\r\n\r\n" +
        "--alt\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nLogo\r\n" +
        "--alt\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<p>Logo <img src=\"cid:logo@example.test\"></p>\r\n" +
        "--alt--\r\n--rel\r\nContent-Type: image/png; name=\"logo.png\"\r\nContent-ID: <logo@example.test>\r\n" +
        "Content-Disposition: inline; filename=\"logo.png\"\r\nContent-Transfer-Encoding: base64\r\n\r\n" +
        System.Convert.ToBase64String(Png) + "\r\n--rel--\r\n";

    // Windows has no ':' in file names, so a Maildir there cannot carry the flags these tests start from.
    private static readonly bool MaildirFlagsFitFileNames = Array.IndexOf(Path.GetInvalidFileNameChars(), ':') < 0;

    private static readonly string AppleMetadata = PropertyList("<key>flags</key><integer>1</integer>" +
        "<key>date-sent</key><integer>1640991601</integer><key>subject</key><string>Plain</string>");

    [Theory]
    [InlineData(EmailStoreFormat.Mbox)]
    [InlineData(EmailStoreFormat.Emlx)]
    [InlineData(EmailStoreFormat.MailboxDirectory)]
    public void Plain_messages_convert_to_pst_under_the_default_settings(EmailStoreFormat format) => WithRoot(root => {
        string destination = Path.Combine(root, "converted.pst");
        EmailStorePstExportReport report = StoreConversion.ToPst(
            CreateStore(root, format, "S", AppleMetadata), destination);

        Assert.True(report.Verification!.IsSuccessful);
        Assert.False(report.HasLoss);
        using EmailStore written = EmailStore.Open(destination);
        EmailDocument document = written.ReadItem(Assert.Single(written.EnumerateItems())).Document;
        Assert.Equal("kept", Assert.Single(document.Headers, header => header.Name == "X-Custom").Value);
        Assert.Equal("Body", document.Body.Text!.TrimEnd());
    });

    [Theory]
    [InlineData(EmailStoreFormat.MailboxDirectory, "ST", "")]
    [InlineData(EmailStoreFormat.MailboxDirectory, "PRS", "")]
    [InlineData(EmailStoreFormat.Emlx, "", "<key>flags</key><integer>16777217</integer>")]
    [InlineData(EmailStoreFormat.Emlx, "", "<key>conversation-id</key><integer>1</integer><key>vendor-value</key><string>only here</string>")]
    public void Mailbox_state_a_pst_drops_is_reported_and_blocks_a_strict_conversion(EmailStoreFormat format, string flags,
        string metadata) => WithRoot(root => {
            if (format == EmailStoreFormat.MailboxDirectory && !MaildirFlagsFitFileNames) return;
            string destination = Path.Combine(root, "converted.pst");
            string source = CreateStore(root, format, flags, PropertyList(metadata));

            Assert.Throws<InvalidOperationException>(() => StoreConversion.ToPst(source, destination, conversionOptions: Strict));
            Assert.False(File.Exists(destination));
            Assert.True(StoreConversion.ToPst(source, destination).HasLoss);
        });

    [Fact]
    public void A_damaged_attachment_does_not_stop_the_other_messages() => WithRoot(root => {
        string source = Path.Combine(root, "source.pst");
        string destination = Path.Combine(root, "converted.pst");
        byte[] payload = Enumerable.Repeat((byte)0xA7, 200_000).ToArray();
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(source)) {
            EmailStoreFolderId folder = writer.AddFolder("Inbox");
            EmailDocument damaged = EmailDocument.Create().Subject("Damaged");
            damaged.AddAttachment(new EmailAttachment { FileName = "scan.bin", Content = payload, Length = payload.Length });
            writer.AddItem(folder, damaged);
            writer.AddItem(folder, EmailDocument.Create().Subject("Intact"));
            writer.Complete();
        }
        byte[] stored = File.ReadAllBytes(source);
        // MS-PST 2.2.2.8.3.2.1: type, level, count and total size of the block list, then the first block, which is now missing.
        int blocks = stored.AsSpan().IndexOf(new byte[] { 1, 1, 25, 0, 0x40, 0x0D, 0x03, 0 });
        Encoding.ASCII.GetBytes("missing!").CopyTo(stored, blocks + 8);
        File.WriteAllBytes(source, stored);

        EmailStorePstExportReport report = StoreConversion.ToPst(source, destination);

        Assert.Equal((1, 1), (report.ItemsWritten, report.ItemsSkipped));
        Assert.True(report.Verification!.IsSuccessful);
        EmailDiagnostic skipped = Assert.Single(report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_PST_CONVERT_ITEM_SKIPPED");
        using (EmailStore input = EmailStore.Open(source)) {
            Assert.Equal(input.EnumerateItems().First().Id.Value, skipped.Location);
        }
        using (EmailStore written = EmailStore.Open(destination)) {
            Assert.Equal("Intact", written.ReadItem(Assert.Single(written.EnumerateItems())).Document.Subject);
        }
        Assert.ThrowsAny<Exception>(() => StoreConversion.ToPst(source, Path.Combine(root, "stopped.pst"),
            conversionOptions: new EmailStorePstExportOptions { ContinueOnError = false }));
    });

    public static TheoryData<string, string, string, string, bool, bool> Placements => new TheoryData<string, string, string, string, bool, bool> {
        // Body, file, part headers, container, rendering position, inline
        { "<img src=\"cid:part@example.test\">", "picture.png", "Content-ID: <part@example.test>\r\nContent-Disposition: attachment\r\n", "mixed", false, false },
        { "<img src=\"cid:part@example.test\">", "picture.png", "Content-ID: <part@example.test>\r\n", "mixed", false, true },
        { "<img src=\"cid:part@example.test\">", "picture.png", "Content-ID: <part@example.test>\r\n", "related", false, true },
        { "<p>Text</p>", "picture.png", "Content-ID: <part@example.test>\r\n", "related", false, true },
        { "<p>Text</p>", "picture.png", "Content-ID: <part@example.test>\r\n", "mixed", false, false },
        { "<p>Text</p>", "picture.png", "Content-Disposition: inline\r\n", "mixed", false, true },
        { "<p>Text</p>", "picture.png", "", "mixed", true, false },
        { "{\\rtf1 Text}", "picture.png", "", "mixed", true, true },
        { "{\\rtf1 Text}", "picture.png", "Content-Disposition: attachment\r\n", "mixed", true, false },
        { "{\\rtf1 Text}", "report.pdf", "", "mixed", true, false },
    };

    [Theory]
    [MemberData(nameof(Placements))]
    public void Every_format_agrees_whether_the_body_shows_an_attachment(string body, string fileName, string headers, string container,
        bool hasPosition, bool inline) => WithRoot(root => {
            bool isRichText = body.StartsWith("{", StringComparison.Ordinal);
            EmailDocument source = EmailDocument.Load(Encoding.ASCII.GetBytes("Subject: Placed\r\nMIME-Version: 1.0\r\n" +
                "Content-Type: multipart/" + container + "; boundary=x\r\n\r\n--x\r\nContent-Type: text/" + (isRichText ? "rtf" : "html") + "\r\n\r\n" + body +
                "\r\n--x\r\nContent-Type: " + (fileName == "picture.png" ? "image/png" : "application/pdf") + "; name=" + fileName + "\r\n" + headers + "\r\nData\r\n--x--\r\n"));
            if (hasPosition) source.Attachments[0].RenderingPosition = 4;
            string path = Path.Combine(root, "placed.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddItem(writer.AddFolder("Inbox"), source);
                writer.Complete();
            }
            using EmailStore store = EmailStore.Open(path);
            EmailStoreItemReference item = Assert.Single(store.EnumerateItems());
            EmailDocument stored = store.ReadItem(item).Document;
            var readings = new List<(string Name, EmailDocument Document)> {
                ("PST", stored),
                ("PST metadata", store.ReadItem(item, new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.AttachmentMetadata }).Document),
                ("TNEF", Reopen(source, EmailFileFormat.Tnef)),
                ("MSG", Reopen(source, EmailFileFormat.OutlookMsg)),
                ("EML of the PST item", Reopen(stored, EmailFileFormat.Eml)),
                ("MSG of the PST item", Reopen(stored, EmailFileFormat.OutlookMsg))
            };
            // A MIME part has no rendering position, which only an Outlook item can carry.
            if (!hasPosition) readings.Add(("EML", Reopen(source, EmailFileFormat.Eml)));

            Assert.All(readings, reading => Assert.True(inline == Assert.Single(reading.Document.Attachments).IsInline, reading.Name));
            // The body that was read only to place the attachment is not part of the answer.
            Assert.Null(readings[1].Document.Body.Html);
            Assert.Null(readings[1].Document.Body.Rtf);

            static EmailDocument Reopen(EmailDocument document, EmailFileFormat format) => EmailDocument.Load(
                document.ToBytes(new EmailSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report }));
        });

    [Fact]
    public void Mime_details_of_an_attachment_survive_a_pst() => WithRoot(root => {
        const string message = "Subject: Export\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain\r\n\r\nText\r\n" +
            "--x\r\nContent-Type: text/csv; charset=\"iso-8859-2\"; header=present; name=list.csv\r\n" +
            "Content-ID: <f_1@mail.example.test>\r\nContent-Disposition: attachment; filename=list.csv\r\n\r\na;b\r\n--x--\r\n";

        EmailAttachment attachment = Assert.Single(Convert(root, CreateStore(root, EmailStoreFormat.Mbox, "", "", message)).Attachments);

        Assert.False(attachment.IsInline);
        Assert.False(attachment.IsHidden);
        Assert.Equal("f_1@mail.example.test", attachment.ContentId);
        Assert.Equal(new[] { "charset=iso-8859-2", "header=present" },
            attachment.ContentTypeParameters.Select(item => item.Key + "=" + item.Value).OrderBy(item => item, StringComparer.Ordinal));
    });

    private static EmailStorePstExportOptions Strict => new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail };

    [Fact]
    public void Deeply_nested_attached_messages_convert_with_the_default_limits() => WithRoot(root => {
        const int depth = 15;
        string message = "Subject: Innermost\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nText\r\n";
        for (int level = 0; level < depth; level++) {
            string boundary = "level-" + level.ToString(CultureInfo.InvariantCulture);
            message = "Subject: " + boundary + "\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=" + boundary +
                "\r\n\r\n--" + boundary + "\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nText\r\n--" + boundary +
                "\r\nContent-Type: message/rfc822\r\n\r\n" + message + "\r\n--" + boundary + "--\r\n";
        }
        EmailDocument document = Convert(root, CreateStore(root, EmailStoreFormat.Mbox, "", "", message));

        for (int level = 0; level < depth; level++) document = Assert.Single(document.Attachments).EmbeddedDocument!;
        Assert.Equal("Innermost", document.Subject);
    });

    [Fact]
    public void Html_mail_with_an_inline_image_keeps_the_link_between_body_and_image() => WithRoot(root => {
        EmailDocument document = Convert(root, CreateStore(root, EmailStoreFormat.Mbox, "", "", InlineImageMessage));

        EmailAttachment image = Assert.Single(document.Attachments);
        Assert.Contains("cid:" + image.ContentId, document.Body.Html);
        Assert.Equal("image/png", image.ContentType);
        Assert.True(image.IsInline);
        Assert.True(image.IsHidden);
        Assert.Equal(Png, ReadContent(image));
        // Written back as MIME, the image belongs to the HTML body again instead of being a separate attachment.
        using var reopened = new EmailDocumentReader().ReadDocument(document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml, LossPolicy = OfficeLossPolicy.Report }));
        Assert.True(Assert.Single(reopened.Document.Attachments).IsMimeRelated);
    });

    [Theory]
    [InlineData("FRS", true, 102)]
    [InlineData("PS", false, 104)]
    public void Maildir_state_becomes_outlook_state_and_returns(string flags, bool flagged, int verb) => WithRoot(root => {
        if (!MaildirFlagsFitFileNames) return;
        EmailDocument document = Convert(root, CreateStore(root, EmailStoreFormat.MailboxDirectory, flags, ""));

        AssertState(document, flagged, verb);
        string maildir = Path.Combine(root, "returned");
        StoreConversion.ToMailbox(Path.Combine(root, "converted.pst"), maildir, MailboxTarget.Maildir,
            options: new EmailStoreFolderExportOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.EndsWith("2," + flags, Path.GetFileName(Assert.Single(
            Directory.EnumerateFiles(maildir, "*.officeimo*", SearchOption.AllDirectories))));
    });

    [Fact]
    public void An_apple_mail_message_converts_and_its_bookkeeping_is_listed() => WithRoot(root => {
        // Read, answered, flagged, not junk, priority 3, attachment count 63 and an undocumented high bit.
        const long flags = 0x202000000L | 0x3FC00L | 0x15;
        EmailDocument document = Convert(root, CreateStore(root, EmailStoreFormat.Emlx, "", PropertyList(
            "<key>conversation-id</key><integer>48213</integer><key>date-last-viewed</key><integer>1640995200</integer>" +
            "<key>date-received</key><integer>1640991700</integer><key>date-sent</key><integer>1640991601</integer>" +
            "<key>original-mailbox</key><string>imap://host.example.test/INBOX</string>" +
            "<key>remote-id</key><string>4711</string>" +
            "<key>flags</key><integer>" + flags.ToString(CultureInfo.InvariantCulture) + "</integer>" +
            "<key>subject</key><string>Plain</string>")), out EmailStorePstExportReport report);

        EmailDiagnostic bookkeeping = Assert.Single(report.NativeDiagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_PST_APPLE_MAIL_BOOKKEEPING");
        Assert.Equal(OfficeDiagnosticSeverity.Information, bookkeeping.Severity);
        foreach (string value in new[] { "conversation-id=48213", "date-last-viewed=1640995200", "remote-id=4711",
            "original-mailbox=imap://host.example.test/INBOX", "flags bits 31 and up=0x4", "flags attachment count=63",
            "flags not junk=true" }) {
            Assert.Contains(value, bookkeeping.Message);
        }
        AssertState(document, flagged: true, verb: 102);
        Assert.Equal(1640991700, document.ReceivedDate!.Value.ToUnixTimeSeconds());
    });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_full_report_drops_information_but_never_a_loss(bool endsWithLoss) => WithRoot(root => {
        string destination = Path.Combine(root, "many.pst");
        using EmailStorePstWriter writer = EmailStorePstWriter.Create(destination,
            new EmailStorePstWriterOptions { MaxDiagnostics = 2 });
        EmailStoreFolderId folder = writer.AddFolder("Inbox");
        for (int index = 0; index < 5; index++) {
            var document = EmailDocument.Create().Subject("Message");
            document.Properties["Emlx:Metadata"] = new Dictionary<string, object?> { ["remote-id"] = "42" };
            if (endsWithLoss && index == 4) document.Properties["Emlx:Flag:Deleted"] = true;
            writer.AddItem(folder, document);
        }

        if (endsWithLoss) {
            Assert.Contains("Deleted", Assert.Throws<InvalidOperationException>(() => writer.Complete()).Message);
        } else {
            EmailStorePstWriteReport report = writer.Complete();
            Assert.False(report.HasLoss);
            Assert.Contains(report.NativeDiagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_PST_WRITE_INFORMATION_OMITTED");
        }
    });

    [Fact]
    public void An_attached_message_converts_when_all_its_parts_match() => WithRoot(root => {
        string attached = "From: a@example.test\r\nTo: b@example.test\r\nSubject: Forwarded\r\n" +
            "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=outer\r\n\r\n--outer\r\n" +
            "Content-Type: text/plain\r\n\r\nSee attached\r\n--outer\r\nContent-Type: message/rfc822\r\n\r\n" +
            InlineImageMessage + "\r\n--outer--\r\n";
        EmailDocument document = Convert(root, CreateStore(root, EmailStoreFormat.Mbox, "", "", attached));

        EmailDocument inner = Assert.Single(document.Attachments).EmbeddedDocument!;
        Assert.Equal("Picture", inner.Subject);
        Assert.Equal("Anna", Assert.Single(inner.Recipients).Address.DisplayName);
        Assert.Equal(Png, ReadContent(Assert.Single(inner.Attachments)));

        string source = Path.Combine(root, "source.mbox");
        using EmailStore session = EmailStore.Open(source);
        EmailDocument altered = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;
        altered.Attachments[0].EmbeddedDocument!.Attachments[0].Content![0] ^= 1;
        Assert.False(PstWriterProjection.Compare(altered, document,
            EmailSemanticComparisonOptions.Defaults, CancellationToken.None).IsMatch);
    });

    [Fact]
    public void Html_only_messages_convert_to_pst_under_the_default_settings() => WithRoot(root => {
        const string html = "<p>First</p><p>Second</p>";
        string source = CreateStore(root, EmailStoreFormat.Mbox, "", "",
            Message.Replace("text/plain", "text/html").Replace("Body\r\n", html + "\r\n"));

        EmailDocument stored = Convert(root, source);

        Assert.Equal(html, stored.Body.Html!.TrimEnd());
        using EmailStore session = EmailStore.Open(source);
        EmailDocument original = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;
        Assert.Null(original.Body.Text);
        AssertMatches(true);
        // Only the text derived from this HTML is accepted.
        stored.Body.Text += "!";
        AssertMatches(false);

        void AssertMatches(bool expected) => Assert.Equal(expected, PstWriterProjection.Compare(original, stored,
            EmailSemanticComparisonOptions.Defaults, CancellationToken.None).IsMatch);
    });

    [Fact]
    public void Verification_rejects_every_altered_source_value() => WithRoot(root => {
        string destination = Path.Combine(root, "converted.pst");
        string source = CreateStore(root, EmailStoreFormat.Mbox, "", "");
        StoreConversion.ToPst(source, destination, conversionOptions: Strict);
        using EmailStore written = EmailStore.Open(destination);
        EmailDocument stored = written.ReadItem(Assert.Single(written.EnumerateItems())).Document;

        AssertMatches(_ => { }, expected: true);
        // Each value below sits next to one the writer creates or stores in another form.
        AssertMatches(document => document.MessageClass = "IPM.Note.Custom");
        AssertMatches(document => document.Body.Text += "!");
        AssertMatches(document => document.AddHeader(new EmailHeader("X-Dropped", "value")));
        AssertMatches(document => document.Date = document.Date!.Value.AddSeconds(1));
        AssertMatches(document => document.Recipients[0].Address.DisplayName = "Renamed");
        AssertMatches(document => document.RecipientList.RemoveAt(1));
        AssertMatches(document => document.Recipients[0].MapiProperties.Add(
            new MapiProperty(0x3A40, MapiPropertyType.Boolean, true)));
        AssertMatches(document => document.AddMapiProperty(
            new MapiProperty(0x0E04, MapiPropertyType.Unicode, "Original list")));

        void AssertMatches(Action<EmailDocument> change, bool expected = false) {
            using EmailStore session = EmailStore.Open(source);
            EmailDocument document = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;
            change(document);
            Assert.Equal(expected, PstWriterProjection.Compare(document, stored,
                EmailSemanticComparisonOptions.Defaults, CancellationToken.None).IsMatch);
        }
    });

    private static EmailDocument Convert(string root, string source) => Convert(root, source, out _);

    private static EmailDocument Convert(string root, string source, out EmailStorePstExportReport report) {
        string destination = Path.Combine(root, "converted.pst");
        report = StoreConversion.ToPst(source, destination, conversionOptions: Strict);
        Assert.True(report.Verification!.IsSuccessful);
        Assert.False(report.HasLoss);
        // Attachment bytes are copied on read, so the document outlives the session.
        using EmailStore session = EmailStore.Open(destination);
        return session.ReadItem(Assert.Single(session.EnumerateItems())).Document;
    }

    private static void AssertState(EmailDocument document, bool flagged, int verb) {
        Assert.True(document.MessageMetadata.IsRead);
        Assert.Equal(flagged, document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged);
        Assert.Equal(verb, document.MapiProperties.Single(property => property.PropertyId == 0x1081).Value);
    }

    private static byte[] ReadContent(EmailAttachment attachment) {
        using Stream stream = attachment.OpenContentStream();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private static string CreateStore(string root, EmailStoreFormat format, string maildirFlags, string appleMetadata,
        string message = Message) {
        string path = Path.Combine(root, "source" + (format == EmailStoreFormat.Emlx ? ".emlx" :
            format == EmailStoreFormat.Mbox ? ".mbox" : string.Empty));
        if (format == EmailStoreFormat.MailboxDirectory) {
            foreach (string name in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(path, name));
            File.WriteAllText(Path.Combine(path, "cur", "1.host" + (MaildirFlagsFitFileNames ? ":2," + maildirFlags : string.Empty)), message);
        } else {
            File.WriteAllText(path, format == EmailStoreFormat.Emlx
                ? message.Length.ToString(CultureInfo.InvariantCulture) + "\n" + message + appleMetadata
                : "From sender@example.test Sat Jan 01 00:00:01 2022\r\n" + message + "\r\n");
        }
        return path;
    }

    private static string PropertyList(string entries) =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<plist version=\"1.0\"><dict>" + entries + "</dict></plist>\n";

    [Theory]
    [InlineData("X-SOCIALPROFILE:https://social.example/ada", "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE", "X-SOCIALPROFILE", true)]
    [InlineData("ADR:;;1 Main;Town;;;\r\nADR:;;2 Main;Town;;;", "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE", "ADR (more than one of a type)", true)]
    [InlineData("PHOTO;VALUE=uri:https://pictures.example/ada.jpg", "EMAIL_VCARD_PHOTO_ADDRESS_NOT_PROJECTED", "web address", true)]
    [InlineData("UID:contact-123", "EMAIL_VCARD_DETAILS_NOT_PROJECTED", "UID", false)]
    public void Contact_card_data_a_pst_cannot_hold_is_reported(string property, string code, string detail, bool isLost) => WithRoot(root => {
        using VCardDocument cards = VCardDocument.Load(Encoding.UTF8.GetBytes(
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\n" + property + "\r\nEND:VCARD\r\n"));
        EmailDocument contact = Assert.Single(EmailPortableContentImport.FromVCards(cards).Value);
        string path = Path.Combine(root, "contacts.pst");

        using (EmailStorePstWriter strict = EmailStorePstWriter.Create(path)) {
            strict.AddItem(strict.AddFolder("Contacts"), contact);
            if (isLost) Assert.Throws<InvalidOperationException>(() => strict.Complete());
            else strict.Complete();
        }
        Assert.Equal(!isLost, File.Exists(path));

        using EmailStorePstWriter writer = EmailStorePstWriter.Create(Path.Combine(root, "reported.pst"),
            new EmailStorePstWriterOptions { LossPolicy = OfficeLossPolicy.Report });
        writer.AddItem(writer.AddFolder("Contacts"), contact);
        EmailStorePstWriteReport report = writer.Complete();

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, value => value.Code == code);
        Assert.Contains(detail, diagnostic.Message);
        Assert.Equal(isLost ? OfficeConversionLossKind.Omission : OfficeConversionLossKind.None, diagnostic.LossKind);
    });

    private static void WithRoot(Action<string> test) {
        string root = Path.Combine(Path.GetTempPath(), "OfficeIMO.Email.PstMime." + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            test(root);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}
