using System.Globalization;
using System.Security.Cryptography;
using OfficeIMO.Email.Store;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;
using static OfficeIMO.Email.Tests.NsfTestDatabase;

namespace OfficeIMO.Email.Tests;

public sealed class NsfStoreReaderTests {
    private static readonly DateTime Posted = new(2026, 3, 2, 10, 15, 30, DateTimeKind.Utc);

    [Fact]
    public void ReadsInternetMailWithACompressedAttachmentFromASharedBucket() {
        byte[] database = CreateMimeDatabase(inBucket: true);
        using var input = new MemoryStream(database);
        input.Position = 5;
        Assert.Equal(EmailStoreFormat.Nsf, EmailStoreReader.DetectFormat(input, "renamed.bin"));

        using EmailStoreSession session = EmailStoreSession.Open(input, "jdoe.nsf");
        Assert.Equal("jdoe", Assert.Single(session.Folders).Name);
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        EmailStoreItemSummary summary = session.ReadSummary(reference);
        Assert.Equal("Quarterly report", summary.Subject);
        Assert.Equal(true, summary.HasAttachments);

        EmailStoreItem item = session.ReadItem(reference);
        Assert.Equal("ada@example.com", item.Document.From?.Address);
        Assert.Equal("grace@example.com", Assert.Single(item.Document.Recipients).Address.Address);
        Assert.Equal("See the attachment.", item.Document.Body.Text?.Trim());
        Assert.Equal(new DateTimeOffset(2026, 3, 2, 11, 15, 30, TimeSpan.FromHours(1)), item.Document.Date);
        EmailAttachment attachment = Assert.Single(item.Document.Attachments);
        Assert.Equal("letters.txt", attachment.FileName);
        Assert.Equal("AAB", Encoding.ASCII.GetString(attachment.Content!));
        Assert.Equal(EmailStoreItemReadParts.None, item.ContentAvailability.IndeterminateParts);
        Assert.Equal(database, input.ToArray());
    }

    [Fact]
    public void ReadsNotesRichTextAndKeepsNamesApartFromInternetAddresses() {
        byte[] file = Encoding.ASCII.GetBytes("original bytes");
        var builder = new NsfTestDatabase { Version = 52 };
        Item attachment = builder.AddFile("plan.txt", file, file.Length, hash: Sha1(file));
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("Subject", "Plan"), Time("PostedDate", Posted), Text("Importance", "1"),
            Text("From", "CN=Jane Doe/O=Example"), TextList("SendTo", "CN=John Roe/O=Example", "Ada <ada@example.com>"),
            TextList("INetSendTo", "john.roe@example.com", "."),
            // Group 1 is code page 850, group 14 is UTF-16.
            RichText(Paragraph, TextRun(new byte[] { (byte)'C', (byte)'a', (byte)'f', 0x01, 0x82 }, fontFlags: 1),
                Paragraph, TextRun(new byte[] { 0x14, 0x20, 0xAC, (byte)' ', (byte)'<', (byte)'5' })),
            attachment
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailDocument document = session.ReadItem(Assert.Single(session.EnumerateItems()),
            new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true }).Document;

        Assert.Equal("Jane Doe/Example", document.From?.DisplayName);
        Assert.Null(document.From?.Address);
        Assert.Equal(new[] { "john.roe@example.com", "ada@example.com" }, document.Recipients.Select(recipient => recipient.Address.Address));
        Assert.Equal(new DateTimeOffset(Posted), document.Date);
        Assert.Equal(EmailMessageImportance.High, document.MessageMetadata.Importance);
        Assert.Equal("Caf\u00e9\r\n\u20ac <5", document.Body.Text);
        Assert.Contains("<b>Caf\u00e9</b>", document.Body.Html);
        Assert.Contains("\u20ac &lt;5", document.Body.Html);
        using Stream opened = Assert.Single(document.Attachments).OpenContentStream();
        using var reader = new StreamReader(opened, Encoding.ASCII);
        Assert.Equal("original bytes", reader.ReadToEnd());
    }

    [Fact]
    public void ExportsMessagesAndProjectsThemThroughTheReader() {
        using var input = new MemoryStream(CreateMimeDatabase(inBucket: false));
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddEmailStoreHandler().Build();
        Assert.Contains(reader.ReadDocument(input, "mail.nsf").Chunks,
            chunk => chunk.Text.Contains("Quarterly report", StringComparison.Ordinal));

        string destination = Path.Combine(Path.GetTempPath(), "officeimo-nsf-" + Guid.NewGuid().ToString("N"));
        try {
            using EmailStoreSession session = EmailStoreSession.Open(input, "mail.nsf");
            EmailStoreExportEntry entry = Assert.Single(session.SaveAsMessages(destination).Entries);
            Assert.True(entry.Succeeded);
            using EmailReadResult exported = new EmailDocumentReader().ReadDocument(entry.DestinationPath!);
            Assert.Equal("Quarterly report", exported.Document.Subject);
            Assert.Equal("AAB", Encoding.ASCII.GetString(Assert.Single(exported.Document.Attachments).Content!));
        } finally {
            if (Directory.Exists(destination)) Directory.Delete(destination, recursive: true);
        }
    }

    [Fact]
    public void ListsOnlyMessagesThatWereNotDeleted() {
        var builder = new NsfTestDatabase();
        builder.AddNote(Memo("Kept"));
        builder.AddNote(Memo("Deleted"), status: 0x0001);
        builder.AddNote(Memo("In the trash"), status: 0x8001);
        builder.AddNote(new[] { Text("Form", "Appointment"), Text("From", "CN=Jane Doe/O=Example"), TextList("SendTo", "x") });
        builder.AddNote(Memo("Profile").Append(Text("$Name", "$profile")));

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");

        Assert.Equal(new[] { "Kept" }, session.EnumerateItems().Select(reference => session.ReadSummary(reference).Subject));
        EmailStoreDiagnostic others = Assert.Single(session.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_OTHER_DOCUMENTS");
        Assert.StartsWith("2 ", others.Message);
    }

    [Theory]
    [InlineData("lz1")]
    [InlineData("external")]
    [InlineData("checksum")]
    public void ReportsAttachmentsItCannotRestore(string problem) {
        byte[] file = Encoding.ASCII.GetBytes("original bytes");
        var builder = new NsfTestDatabase { Version = 52 };
        Item attachment = builder.AddFile("plan.txt", file, file.Length, compression: problem == "lz1" ? 2 : 0,
            hash: problem == "checksum" ? new string('0', 40) : null);
        if (problem == "external") UInt32(attachment.Value, 2, 0x10000);
        builder.AddNote(Memo("Plan").Append(attachment));

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));

        EmailAttachment unavailable = Assert.Single(item.Document.Attachments);
        Assert.Equal("plan.txt", unavailable.FileName);
        Assert.Null(unavailable.Content);
        Assert.True(item.ContentAvailability.IsPotentiallyPartial);
        Assert.Contains(EmailStoreItemReadParts.AttachmentContent.ToString(), item.ContentAvailability.IndeterminateParts.ToString());
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE");
    }

    [Fact]
    public void ReportsAnEncryptedBodyAndKeepsTheReadableFields() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("Subject", "Secret"), Text("From", "CN=Jane Doe/O=Example"),
            new Item("Body", 0x0001, Encrypted, new byte[] { 1, 2, 3, 4 })
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));

        Assert.Equal("Secret", item.Document.Subject);
        Assert.Null(item.Document.Body.Text);
        Assert.True(item.ContentAvailability.IsPotentiallyPartial);
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_MESSAGE_ENCRYPTED");
    }

    [Theory]
    [InlineData(55u, 0u, "55")]
    [InlineData(43u, 0x81010000u, "encrypted")]
    public void RefusesDatabasesItCannotReadWithTheReason(uint version, uint trailer, string reason) {
        var builder = new NsfTestDatabase { Version = version, EncryptionTrailer = trailer };
        builder.AddNote(Memo("Hidden"));

        var exception = Assert.Throws<OfficeInvalidFileException>(
            () => EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf"));

        Assert.Contains(reason, exception.Message);
    }

    [Fact]
    public void SkipsADamagedNoteAndReadsTheOthers() {
        var builder = new NsfTestDatabase();
        builder.AddNote(Memo("Damaged"));
        builder.AddNote(Memo("Intact"));
        byte[] database = builder.ToArray();
        // The record no longer repeats the identifier that leads to it.
        database[builder.Offsets[0] + 6] ^= 0xFF;

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf");

        Assert.Equal("Intact", session.ReadSummary(Assert.Single(session.EnumerateItems())).Subject);
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_NOTE_UNREADABLE");
    }

    [Fact]
    public void FailsOnlyWithInvalidDataWhenInputIsTruncatedOrAltered() {
        byte[] original = CreateMimeDatabase(inBucket: true);
        var random = new Random(20260302);
        for (int round = 0; round < 400; round++) {
            byte[] database = (byte[])original.Clone();
            if (round % 4 == 0) Array.Resize(ref database, random.Next(1, database.Length));
            else for (int change = 0; change < 1 + round % 3; change++) {
                // Most of a small database is empty, so only bytes with content are altered.
                int offset;
                do offset = random.Next(10, database.Length); while (database[offset] == 0);
                database[offset] = (byte)random.Next(256);
            }
            try {
                using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf");
                foreach (EmailStoreItemReference reference in session.EnumerateItems()) {
                    session.ReadSummary(reference);
                    session.ReadItem(reference);
                }
            } catch (Exception exception) when (exception is OfficeInvalidFileException || exception is InvalidDataException || exception is OfficeLimitExceededException) {
            }
        }
    }

    private static IEnumerable<Item> Memo(string subject) => new[] {
        Text("Form", "Memo"), Text("Subject", subject), Text("From", "CN=Jane Doe/O=Example"), Time("PostedDate", Posted),
        RichText(Paragraph, TextRun(Encoding.ASCII.GetBytes("Text")))
    };

    private static byte[] CreateMimeDatabase(bool inBucket) {
        const string boundary = "--part\r\n";
        // Checksum 196, a code table of 8 bytes with A = 1, B = 01 and end = 00, then A, A, B and end.
        byte[] compressed = { 196, 0, 0, 0, 8, 0, 65, 0, 0xFF, 0xFF, 66, 0, 0, 1, 0xD0 };
        var builder = new NsfTestDatabase();
        Item file = builder.AddFile("letters.txt", compressed, 3, compression: 1, isMessageText: false);
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("SendTo", "To", "grace@example.com"),
            Header("Subject", "Subject", "Quarterly report"), Header("PostedDate", "Date", "Mon, 2 Mar 2026 11:15:30 +0100"),
            Header("MIME_Version", "MIME-Version", "1.0"),
            MimePart(1, string.Empty, "Content-Type: multipart/mixed; boundary=part\r\n\r\n", string.Empty),
            MimePart(2, boundary, "Content-Type: text/plain; charset=us-ascii\r\n\r\n", "See the attachment.\r\n"),
            MimePart(2, "\r\n" + boundary,
                "Content-Type: text/plain; name=letters.txt\r\nContent-Disposition: attachment; filename=letters.txt\r\n" +
                "Content-Transfer-Encoding: base64\r\n\r\n", "letters.txt", isStoredAsFile: true),
            MimePart(1, "\r\n--part--\r\n", string.Empty, string.Empty),
            file
        }, inBucket);
        return builder.ToArray();
    }

    private static string Sha1(byte[] bytes) {
        using SHA1 hash = SHA1.Create();
        return string.Concat(hash.ComputeHash(bytes).Select(value => value.ToString("x2", CultureInfo.InvariantCulture)));
    }
}
