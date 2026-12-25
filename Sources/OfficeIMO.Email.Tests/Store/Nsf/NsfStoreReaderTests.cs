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
        using var input = new MemoryStream((byte[])database.Clone());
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
                Paragraph, TextRun(new byte[] { 0x14, 0x20, 0xAC, (byte)' ', (byte)'<', (byte)'5' }), FileIcon()),
            attachment
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()),
            new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true });
        EmailDocument document = item.Document;

        Assert.False(item.ContentAvailability.IsPotentiallyPartial);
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
        builder.AddNote(new[] {
            Text("Form", "Appointment"), Header("From", "From", "Ada <ada@example.com>"),
            MimePart(2, string.Empty, "Content-Type: text/plain\r\n\r\n", "Agenda")
        });
        builder.AddNote(Memo("Profile").Append(Text("$Name", "$profile")));

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");

        Assert.Equal(new[] { "Kept" }, session.EnumerateItems().Select(reference => session.ReadSummary(reference).Subject));
        EmailStoreDiagnostic others = Assert.Single(session.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_OTHER_DOCUMENTS");
        Assert.StartsWith("3 ", others.Message);
    }

    // In real databases the second or a later index bucket often begins before the end of the one before it.
    [Fact]
    public void ReadsAnIndexWhoseBucketsOverlap() {
        var builder = new NsfTestDatabase { FirstIndexLength = 2 };
        string[] subjects = { "One", "Two", "Three", "Four" };
        foreach (string subject in subjects) builder.AddNote(Memo(subject));

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");

        Assert.Equal(subjects, session.EnumerateItems().Select(reference => session.ReadSummary(reference).Subject));
        Assert.DoesNotContain(session.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
    }

    [Fact]
    public void ListsEachMessageOnceInItsNotesFolder() {
        var builder = new NsfTestDatabase();
        uint inbox = builder.AddNote(Received("Inbox"));
        uint filed = builder.AddNote(Received("Filed"));
        uint filedTwice = builder.AddNote(Received("Filed twice"));
        uint trashed = builder.AddNote(Received("Trashed"));
        uint hidden = builder.AddNote(Memo("Sent and hidden"));
        builder.AddNote(Memo("Sent"));
        builder.AddNote(Memo("Not in Sent").Append(TextList("ExcludeFromView", "S")));
        builder.AddNote(new[] { Text("Form", "Memo"), Text("Subject", "Draft"), Text("From", "CN=Jane Doe/O=Example") });
        uint deleted = builder.AddNote(Received("Deleted"), status: 0x0001);
        uint removed = 0x1102;
        // The list of a folder keeps the identifiers of messages that no longer exist.
        builder.AddFolder("($Inbox)", new[] { inbox, filed, filedTwice, trashed, deleted, removed });
        builder.AddFolder("Work \\ Beta | beta", new[] { filedTwice });
        builder.AddFolder("Alpha", new[] { filed, filedTwice });
        builder.AddFolder("(Papierkorb)|($Trash)", new[] { trashed });
        builder.AddFolder("(Group Calendars)|Group Calendars", new[] { hidden });
        // Older versions made a folder of the user with this name.
        builder.AddFolder("Drafts", Array.Empty<uint>());
        builder.AddView("($Sent)");
        builder.AddView("($Drafts)|$Drafts");
        builder.AddView("By Date");

        string destination = Path.Combine(Path.GetTempPath(), "officeimo-nsf-folders-" + Guid.NewGuid().ToString("N"));
        try {
            using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "jdoe.nsf");
            Assert.Equal(new[] {
                ("Inbox", null, EmailStoreSpecialFolderKind.Inbox, "Inbox"),
                ("Drafts", null, EmailStoreSpecialFolderKind.Drafts, "Draft"),
                ("Sent", null, EmailStoreSpecialFolderKind.SentItems, "Sent and hidden, Sent"),
                ("Trash", null, EmailStoreSpecialFolderKind.DeletedItems, "Trashed"),
                ("Alpha", null, EmailStoreSpecialFolderKind.Unknown, "Filed, Filed twice"),
                ("Drafts", null, EmailStoreSpecialFolderKind.Drafts, string.Empty),
                ("Work", (string?)null, EmailStoreSpecialFolderKind.Unknown, string.Empty),
                ("Beta", "Work", EmailStoreSpecialFolderKind.Unknown, string.Empty),
                ("jdoe", null, EmailStoreSpecialFolderKind.Unknown, "Not in Sent")
            }, session.Folders.Select(folder => (folder.Name, session.Folders.SingleOrDefault(parent => parent.Id == folder.ParentId)?.Name,
                folder.SpecialFolderKind, string.Join(", ", session.EnumerateItems(new EmailStoreEnumerationOptions { FolderId = folder.Id })
                    .Select(reference => session.ReadSummary(reference).Subject)))));
            Assert.All(session.Folders, folder => Assert.Equal(folder.ItemCount,
                session.EnumerateItems(new EmailStoreEnumerationOptions { FolderId = folder.Id }).Count()));

            string[]? FoldersOf(string subject) => session.EnumerateItems().Select(reference => session.ReadItem(reference).Document)
                .Single(document => document.Subject == subject).Properties.TryGetValue("Nsf:Folders", out object? value) ? (string[]?)value : null;
            Assert.Equal(new[] { "Alpha", "Work\\Beta", "Inbox" }, FoldersOf("Filed twice"));
            Assert.Equal(new[] { "(Group Calendars)" }, FoldersOf("Sent and hidden"));
            Assert.Null(FoldersOf("Sent"));
            Assert.StartsWith("3 ", Assert.Single(session.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_SEVERAL_FOLDERS").Message);

            Directory.CreateDirectory(destination);
            session.SaveAsPst(Path.Combine(destination, "mail.pst"));
            using EmailStoreSession exported = EmailStoreSession.Open(Path.Combine(destination, "mail.pst"));
            Assert.Equal(new[] {
                "Alpha/Filed", "Alpha/Filed twice", "Deleted Items/Trashed", "Drafts/Draft", "Inbox/Inbox", "Sent/Sent", "Sent/Sent and hidden",
                "jdoe/Not in Sent"
            }, exported.EnumerateItems().Select(reference => exported.Folders.Single(folder => folder.Id == reference.FolderId).Name + "/" +
                exported.ReadSummary(reference).Subject).OrderBy(path => path, StringComparer.Ordinal));
        } finally {
            if (Directory.Exists(destination)) Directory.Delete(destination, recursive: true);
        }
    }

    [Theory]
    [InlineData("maildir")]
    [InlineData("mbox")]
    [InlineData("tgz")]
    [InlineData("messages")]
    [InlineData("emlx")]
    public void ExportsWriteEachMessageOnceWhenFoldersShareAMessageOrAName(string format) {
        var builder = new NsfTestDatabase();
        uint first = builder.AddNote(Received("First"));
        uint second = builder.AddNote(Received("Second"));
        uint third = builder.AddNote(Received("Third"));
        builder.AddFolder("($Inbox)", new[] { first, second, third });
        // The user has a folder with the name of a system folder, and two folders that differ only in their parent.
        builder.AddFolder("Inbox", new[] { first });
        builder.AddFolder("Work\\Notes: 2026", new[] { first, second });
        string longName = new string('n', 40_000);
        builder.AddFolder("Work\\" + longName, new[] { third });
        builder.AddFolder("Home\\Notes: 2026", Array.Empty<uint>());
        string root = Path.Combine(Path.GetTempPath(), "officeimo-nsf-names-" + Guid.NewGuid().ToString("N"));
        string destination = Path.Combine(root, "out" + (format == "tgz" ? ".tgz" : string.Empty));
        Directory.CreateDirectory(root);
        try {
            using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
            if (format == "messages") Assert.Equal(3, session.SaveAsMessages(destination).SucceededCount);
            else if (format == "emlx") Assert.Equal(3, session.SaveAsMailDirectory(destination, new EmailStoreNativeDirectoryExportOptions {
                Format = EmailStoreNativeDirectoryFormat.Emlx }).SucceededCount);
            else session.ConvertMailbox(destination, format == "maildir" ? EmailStoreMailboxFormat.Maildir
                : format == "mbox" ? EmailStoreMailboxFormat.Mbox : EmailStoreMailboxFormat.ZimbraTgz);

            using EmailStoreSession exported = EmailStoreSession.Open(destination);
            Assert.Equal(new[] { "First: /I", "Second: Work/N", "Third: Work/n" }, exported.EnumerateItems().Select(reference => {
                EmailStoreFolderInfo folder = exported.Folders.Single(item => item.Id == reference.FolderId);
                return exported.ReadSummary(reference).Subject + ": " +
                    exported.Folders.SingleOrDefault(item => item.Id == folder.ParentId)?.Name + "/" + folder.Name[0];
            }).OrderBy(place => place, StringComparer.Ordinal));
            // A directory cannot have this name, and only an mbox tree and an archive have no place for the original.
            Assert.Equal(format is not ("mbox" or "tgz"), exported.Folders.Any(folder => folder.Name == longName));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData("signature")]
    [InlineData("count")]
    [InlineData("order")]
    [InlineData("runs")]
    [InlineData("object")]
    [InlineData("limit")]
    public void KeepsMessagesWhoseFolderCannotBeRead(string damage) {
        var builder = new NsfTestDatabase();
        uint first = builder.AddNote(Received("First"));
        builder.AddNote(Received("Second"));
        uint third = builder.AddNote(Received("Third"));
        // A compressed value of 128 KiB, which is over the limit for the fields of a folder.
        var large = new Item("$FolderIDTable", 0x0003, Summary | 0x8000, new byte[] { 0, 0, 2, 0 });
        uint folder = damage == "limit" ? builder.AddNote(new[] { Text("$TITLE", "Projects"), Text("$Flags", "FY"), large }, noteClass: 8)
            : builder.AddFolder("Projects", new[] { first, third }, table => {
                if (damage == "signature") table[0] = 5;
                else if (damage == "count") table[4] = 3;
                else if (damage == "order") UInt32(table, 24, first);
                else if (damage == "runs") table[6] = 200;
            });
        byte[] database = builder.ToArray();
        // The note after the list of identifiers is the folder.
        if (damage == "object") database[builder.Offsets[(int)(folder - 0x102) / 4 - 1]] = 0x70;

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf");

        Assert.Equal(new[] { "First", "Second", "Third" }, session.EnumerateItems().Select(reference => session.ReadSummary(reference).Subject));
        Assert.Equal(new[] { ("Projects", (int?)0), ("mail", 3) }, session.Folders.Select(item => (item.Name, item.ItemCount)));
        EmailStoreDiagnostic diagnostic = Assert.Single(session.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_FOLDER_UNREADABLE");
        Assert.Contains("Projects", diagnostic.Message);
        Assert.Equal(EmailDataLossRisk.Possible, diagnostic.DataLossRisk);
    }

    // The expected characters come from the ICU table of LMBCS exceptions and the code page that ICU assigns to each group.
    [Theory]
    [InlineData("02 A6 02 9D 02 E3 02 9B", "\u0393\u03AD\u03B9\u03AC")]
    [InlineData("02 B7 02 B8 02 ED 02 FF 02 F7", "\u039C\u039D\u03C2\u00A0\u00B8")]
    [InlineData("02 01 02 06 02 05 02 1A 02 72", "\u037A\u0384\u2015\u21D2\u2265")]
    [InlineData("01 07 01 37 01 40 01 63 01 76 01 7E", "\u2022\u201A\u0152\uFB02\u2122\u20A4")]
    [InlineData("06 01 06 2E 06 1C 06 A5", "\u0101\u0100\u013B\u0105")]
    [InlineData("03 F9 03 EC 05 CF 04 D3 08 FE 0B A1", "\u05E9\u05DC\u041F\u0633\u015F\u0E01")]
    [InlineData("10 93 FA 11 C7 D1 12 A4 A4 13 D6 D0 10 10 B1", "\u65E5\uD55C\u4E2D\u4E2D\uFF71")]
    [InlineData("41 0F 29 42 0F 85", "A\tB\u0085")]
    public void DecodesTheCharacterGroupsOfNotesText(string stored, string expected) {
        byte[] bytes = stored.Split(' ').Select(value => byte.Parse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToArray();
        bool hasUnknown = false;

        Assert.Equal(expected, NsfText.Decode(bytes, 0, bytes.Length, ref hasUnknown));
        Assert.False(hasUnknown);
    }

    [Theory]
    [InlineData("02 91")]
    [InlineData("02 30")]
    [InlineData("03 D9")]
    [InlineData("07 41")]
    [InlineData("0F 60")]
    public void ReportsCodesWithoutACharacter(string stored) {
        byte[] bytes = stored.Split(' ').Select(value => byte.Parse(value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToArray();
        bool hasUnknown = false;

        Assert.Equal("\uFFFD", NsfText.Decode(bytes, 0, bytes.Length, ref hasUnknown));
        Assert.True(hasUnknown);
    }

    [Fact]
    public void ReadsAttachmentsWithLz1Compression() {
        var random = new Random(20260302);
        var content = new List<byte>();
        var chunks = new List<byte[]>();
        var letters = new byte[2500];
        random.NextBytes(letters);
        // Every kind of distance and length, at the limits of its range. Repeated bytes can overlap the ones they produce.
        (int Distance, int Length)[] references = {
            (1, 2), (128, 9), (129, 10), (1920, 25), (1921, 26), (2500, 73), (2, 74), (7, 329), (1000, 330), (3000, 1097), (6015, 9)
        };
        for (int chunk = 0; chunk < 2; chunk++) {
            int start = content.Count;
            var bits = new List<bool>();
            foreach (byte letter in letters) {
                Write(bits, letter, 9);
                content.Add(letter);
            }
            // The longest distance needs more bytes before it.
            foreach ((int distance, int length) in Enumerable.Repeat((2500, 1097), 4).Concat(references)) {
                if (distance <= 128) Write(bits, 0x100 | distance - 1, 9);
                else if (distance <= 1920) Write(bits, 0x1800 | distance - 129, 13);
                else Write(bits, 0x1F000 | distance - 1921, 17);
                if (length < 10) Write(bits, length - 2, 4);
                else if (length < 74) Write(bits, 0x80 + length - 10, 8);
                else Write(bits, 0xC00 + length - 74, 12);
                for (int index = 0; index < length; index++) content.Add(content[content.Count - distance]);
            }
            Write(bits, 0x1FFFF, 17);
            var packed = new byte[(bits.Count + 7) / 8];
            for (int index = 0; index < bits.Count; index++) if (bits[index]) packed[index / 8] |= (byte)(0x80 >> index % 8);
            chunks.Add(Chunk(packed, content.Count - start, 1));
        }
        chunks.Add(Chunk(Encoding.ASCII.GetBytes("unchanged"), 9, 2 | 4));
        content.AddRange(Encoding.ASCII.GetBytes("unchanged"));
        byte[] stored = Join(chunks);
        byte[] tooEarly = (byte[])stored.Clone();
        // The first code refers to a byte before the start of the chunk.
        tooEarly[10] |= 0x80;

        var builder = new NsfTestDatabase { Version = 52 };
        builder.AddNote(Memo("Complete").Append(builder.AddFile("plan.bin", stored, content.Count, compression: 2, hash: Sha1(stored))));
        builder.AddNote(Memo("Longer").Append(builder.AddFile("plan.bin", stored, content.Count + 1, compression: 2)));
        builder.AddNote(Memo("Reference").Append(builder.AddFile("plan.bin", tooEarly, content.Count, compression: 2)));
        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference)).ToArray();

        Assert.Equal(content, Assert.Single(items[0].Document.Attachments).Content);
        Assert.Equal(new[] { false, true, true }, items.Select(item => item.ContentAvailability.IsPotentiallyPartial));
        Assert.All(items.Skip(1), item => Assert.Null(Assert.Single(item.Document.Attachments).Content));

        static void Write(List<bool> bits, int value, int count) {
            while (count-- > 0) bits.Add((value >> count & 1) != 0);
        }
        static byte[] Chunk(byte[] data, int length, int flags) {
            var header = new byte[10];
            UInt32(header, 0, (uint)data.Length);
            UInt32(header, 4, (uint)length);
            UInt16(header, 8, flags);
            return Join(new[] { header, data });
        }
    }

    [Theory]
    [InlineData("lz1")]
    [InlineData("other compression")]
    [InlineData("external")]
    [InlineData("checksum")]
    public void ReportsAttachmentsItCannotRestore(string problem) {
        byte[] file = Encoding.ASCII.GetBytes("original bytes");
        var builder = new NsfTestDatabase { Version = 52 };
        Item attachment = builder.AddFile("plan.txt", file, file.Length, compression: problem == "lz1" ? 2 : problem == "other compression" ? 3 : 0,
            hash: problem == "checksum" ? new string('0', 40) : null);
        if (problem == "external") UInt32(attachment.Value, 2, 0x10000);
        builder.AddNote(Memo("Plan").Append(attachment));

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));

        EmailAttachment unavailable = Assert.Single(item.Document.Attachments);
        Assert.Equal("plan.txt", unavailable.FileName);
        Assert.Null(unavailable.Content);
        Assert.True(item.ContentAvailability.IsPotentiallyPartial);
        Assert.True(item.ContentAvailability.IndeterminateParts.HasFlag(EmailStoreItemReadParts.AttachmentContent));
        Assert.True(item.ContentAvailability.AvailableParts.HasFlag(EmailStoreItemReadParts.AttachmentMetadata));
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE");
    }

    [Fact]
    public void AddsRecipientsAndAttachmentsThatTheInternetMessageLacks() {
        byte[] file = Encoding.ASCII.GetBytes("original bytes");
        var builder = new NsfTestDatabase();
        Item attachment = builder.AddFile("plan.txt", file, file.Length);
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("SendTo", "To", "grace@example.com"),
            Header("PostedDate", "Date", "Mon, 2 Mar 2026 11:15:30 +0100"), TextList("BlindCopyTo", "Hidden <hidden@example.com>"),
            MimePart(1, string.Empty, "Content-Type: multipart/mixed; boundary=part\r\n\r\n", string.Empty),
            MimePart(2, "--part\r\n", "Content-Type: text/plain\r\n\r\n", "Text\r\n"),
            MimePart(2, "\r\n--part\r\n", "Content-Type: text/plain\r\nContent-Disposition: attachment;\r\n filename=notes.txt\r\n\r\n", "Notes"),
            MimePart(1, "\r\n--part--\r\n", string.Empty, string.Empty),
            attachment
        });
        byte[] database = builder.ToArray();

        using (EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf",
                   new EmailStoreReaderOptions { MaxItemCount = 1, MaxAttachmentsPerItem = 2 })) {
            EmailDocument document = session.ReadItem(Assert.Single(session.EnumerateItems()),
                new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true }).Document;
            Assert.Equal(new[] { EmailRecipientKind.To, EmailRecipientKind.Bcc }, document.Recipients.Select(recipient => recipient.Kind));
            Assert.Equal(new[] { "Notes", "original bytes" }, document.Attachments.Select(ReadText));
        }
        using (EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf",
                   new EmailStoreReaderOptions { MaxAttachmentsPerItem = 1 })) {
            Assert.Equal(nameof(EmailStoreReaderOptions.MaxAttachmentsPerItem), Assert.Throws<OfficeLimitExceededException>(
                () => session.ReadItem(Assert.Single(session.EnumerateItems()))).LimitName);
        }
    }

    [Fact]
    public void SummariesFindTheAttachmentsThatReadingReturns() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("SendTo", "To", "grace@example.com"),
            MimePart(2, string.Empty, "Content-Type: image/png; name=dot.png\r\nContent-Transfer-Encoding: base64\r\n\r\n", "AAEC\r\n")
        });
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("SendTo", "To", "grace@example.com"),
            MimePart(2, string.Empty, "Content-Type: text/html\r\n\r\n", "<p>Text</p>")
        });
        // The first text is the body and the second an attachment without a name.
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("SendTo", "To", "grace@example.com"),
            MimePart(1, string.Empty, "Content-Type: multipart/mixed; boundary=part\r\n\r\n", string.Empty),
            MimePart(2, "--part\r\n", "Content-Type: text/plain\r\n\r\n", "Text"),
            MimePart(2, "\r\n--part\r\n", "Content-Type: text/plain\r\n\r\n", "More text"),
            MimePart(1, "\r\n--part--\r\n", string.Empty, string.Empty)
        });
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("From", "CN=Jane Doe/O=Example"),
            RichText(Paragraph, TextRun(Encoding.ASCII.GetBytes("Text")), Picture(new byte[] { 1, 2, 3, 4 }, 4))
        });
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("From", "CN=Jane Doe/O=Example"), RichText(Paragraph, TextRun(Encoding.ASCII.GetBytes("Text")))
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");

        EmailStoreItemReference[] references = session.EnumerateItems().ToArray();
        Assert.Equal(new bool?[] { true, false, true, true, false },
            references.Select(reference => session.ReadSummary(reference).HasAttachments));
        Assert.Equal(new[] { 1, 0, 1, 1, 0 }, references.Select(reference => session.ReadItem(reference).Document.Attachments.Count));
        Assert.Equal(3, session.Search(new EmailStoreQuery(hasAttachments: true)).Results.Count);
    }

    [Fact]
    public void ReadsTheFieldsOfAMessageWhoseBodyHasNoValue() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("SendTo", "To", "grace@example.com"),
            Header("Subject", "Subject", "Plan"), new Item("Body", 0x0019, Placeholder | TypeImplied, Array.Empty<byte>())
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        EmailStoreItem item = session.ReadItem(reference);

        Assert.Equal("Plan", session.ReadSummary(reference).Subject);
        Assert.Null(session.ReadSummary(reference).HasAttachments);
        Assert.Equal("Plan", item.Document.Subject);
        Assert.True(item.ContentAvailability.IsPotentiallyPartial);
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AStrictExportLeavesIncompleteMessagesOut(bool asMailDirectory) {
        var builder = new NsfTestDatabase();
        builder.AddNote(Memo("Complete"));
        builder.AddNote(Memo("Truncated"), status: 0x0010);
        // The second byte has no character in this group.
        builder.AddNote(Memo("Replaced").Append(RichText(Paragraph, TextRun(new byte[] { 65, 0x02, 0x91 }))));
        string root = Path.Combine(Path.GetTempPath(), "officeimo-nsf-export-" + Guid.NewGuid().ToString("N"));
        try {
            foreach (OfficeLossPolicy policy in new[] { OfficeLossPolicy.Fail, OfficeLossPolicy.Report }) {
                using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
                string destination = Path.Combine(root, policy.ToString());
                EmailStoreExportReport Export() => asMailDirectory
                    ? session.SaveAsMailDirectory(destination, new EmailStoreNativeDirectoryExportOptions {
                        Format = EmailStoreNativeDirectoryFormat.Emlx, LossPolicy = policy })
                    : session.SaveAsMessages(destination, new EmailStoreExportOptions { LossPolicy = policy });
                EmailStoreExportReport report = policy == OfficeLossPolicy.Fail
                    ? Assert.IsType<EmailStoreExportReport>(Assert.Throws<OfficeConversionException>(() => Export()).Report)
                    : Export();

                Assert.Equal(new[] { true, policy == OfficeLossPolicy.Report, policy == OfficeLossPolicy.Report },
                    report.Entries.Select(entry => entry.Succeeded));
                Assert.All(report.Entries.Skip(1), entry =>
                    Assert.Contains(entry.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_ITEM_INCOMPLETE"));
                Assert.Equal(policy == OfficeLossPolicy.Report ? 3 : 1,
                    Directory.GetFiles(destination, "*.em*", SearchOption.AllDirectories).Length);
            }
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ABodyStoredAsAFileIsNotAnAttachment() {
        byte[] text = Encoding.ASCII.GetBytes("A long message text");
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("SendTo", "To", "grace@example.com"),
            MimePart(1, string.Empty, "Content-Type: multipart/mixed; boundary=part\r\n\r\n", string.Empty),
            MimePart(2, "--part\r\n", "Content-Type: text/plain\r\n\r\n", "body.txt", isStoredAsFile: true),
            MimePart(2, "\r\n--part\r\n", "Content-Type: text/plain; name=a.txt\r\n\r\n", "a.txt", isStoredAsFile: true),
            MimePart(1, "\r\n--part--\r\n", string.Empty, string.Empty),
            builder.AddFile("body.txt", text, text.Length), builder.AddFile("a.txt", new byte[] { 65, 66 }, 2)
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf",
            new EmailStoreReaderOptions { MaxAttachmentsPerItem = 1, MaxAttachmentBytes = 2, MaxTotalAttachmentBytes = 2 });
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());

        EmailDocument document = session.ReadItem(reference).Document;
        Assert.Equal("A long message text", document.Body.Text);
        Assert.Equal("AB", ReadText(Assert.Single(document.Attachments)));
        Assert.True(session.ReadSummary(reference).HasAttachments);
    }

    [Fact]
    public void ALargeBodyDoesNotHideTheFieldsFromASearch() {
        var builder = new NsfTestDatabase();
        // The body comes before the fields, in several items that each fit into the limit.
        Item body = RichText(Paragraph, TextRun(Encoding.ASCII.GetBytes(new string('t', 400))));
        builder.AddNote(Enumerable.Repeat(body, 5).Concat(Memo("Large")));

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf",
            new EmailStoreReaderOptions { MaxDecodedPropertyBytesPerItem = 1000 });
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());

        Assert.Equal("Large", session.ReadSummary(reference).Subject);
        Assert.Null(session.ReadSummary(reference).HasAttachments);
        Assert.Throws<OfficeLimitExceededException>(() => session.ReadItem(reference));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnUnreadableMimeBodyDoesNotStopASearch(bool isDamaged) {
        var builder = new NsfTestDatabase();
        Item start = MimePart(1, string.Empty, "Content-Type: multipart/mixed; boundary=part\r\n\r\n", string.Empty);
        Item part = MimePart(2, "--part\r\n", "Content-Type: text/plain\r\n\r\n", new string('t', 400) + "\r\n");
        // The first byte is the version of the part.
        if (isDamaged) part.Value[0] = 9;
        // The subject is stored next to the body instead of among the short fields.
        builder.AddNote(new[] { start }.Concat(Enumerable.Repeat(part, isDamaged ? 1 : 5)).Concat(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Text("Subject", "Unreadable body") with { Flags = 0 }
        }));
        builder.AddNote(Memo("Next"));

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf",
            new EmailStoreReaderOptions { MaxDecodedPropertyBytesPerItem = 1000 });

        EmailStoreItemSummary[] found = session.Search(new EmailStoreQuery()).Results.Select(result => result.Summary).ToArray();
        Assert.Equal(new[] { "Unreadable body", "Next" }, found.Select(summary => summary.Subject));
        Assert.Contains("ada@example.com", found[0].From!.ToString(), StringComparison.Ordinal);
        Assert.Null(found[0].HasAttachments);
        Exception? failure = Record.Exception(() => session.ReadItem(session.EnumerateItems().First()));
        Assert.IsType(isDamaged ? typeof(InvalidDataException) : typeof(OfficeLimitExceededException), failure);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AFieldOverTheLimitDoesNotHideTheHeaderFieldsAfterIt(bool isHeader) {
        var builder = new NsfTestDatabase();
        string large = new string('t', 1500);
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), isHeader ? Header("Received", "Received", large) : Text("$Other", large),
            Header("PostedDate", "Date", "Mon, 2 Mar 2026 11:15:30 +0100"),
            MimePart(2, string.Empty, "Content-Type: text/plain\r\n\r\n", "Text")
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf",
            new EmailStoreReaderOptions { MaxDecodedPropertyBytesPerItem = 1000 });
        EmailStoreItemSummary summary = session.ReadSummary(Assert.Single(session.EnumerateItems()));

        Assert.Equal(new DateTimeOffset(Posted), summary.SentAt);
        // Only a header field is needed for the message, so only that one is reported.
        Assert.Equal(isHeader, session.Diagnostics.Any(diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void FieldsThatNoLongerFitDoNotHideTheInternetHeader(bool isBodyReadable) {
        var builder = new NsfTestDatabase();
        // The header fields leave room for one stored date, and there are two.
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("Subject", "Subject", new string('s', 380)),
            Header("PostedDate", "Date", "Mon, 2 Mar 2026 11:15:30 +0100"), Time("DeliveredDate", Posted), Time("$Created", Posted),
            TextList("Categories", "Projects"), MimePart(2, string.Empty, "Content-Type: text/plain\r\n\r\n", new string('t', isBodyReadable ? 4 : 2000))
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf",
            new EmailStoreReaderOptions { MaxDecodedPropertyBytesPerItem = 945 });
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        EmailStoreItemSummary summary = session.ReadSummary(reference);

        Assert.Equal(new string('s', 380), summary.Subject);
        Assert.Contains("ada@example.com", summary.From!.ToString(), StringComparison.Ordinal);
        Assert.Equal(new DateTimeOffset(Posted), summary.SentAt);
        Assert.Contains("$Created, Categories", Assert.Single(session.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE").Message, StringComparison.Ordinal);
        // The caller asked for a limit on the whole item, so reading it still stops there.
        Assert.Throws<OfficeLimitExceededException>(() => session.ReadItem(reference));
    }

    [Fact]
    public void ADamagedValueDoesNotHideTheValuesNextToIt() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("From", "CN=Jane Doe/O=Example"), Text("Subject", "Plan") with { Flags = 0 },
            RichText(Paragraph, TextRun(Encoding.ASCII.GetBytes(new string('t', 2000)))), Text("Importance", "1") with { Flags = 0 }
        }, hasSeparateContent: true);
        byte[] database = builder.ToArray();
        // The file ends inside the body.
        Array.Resize(ref database, database.Length - 1024);

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf");

        EmailStoreItemSummary found = Assert.Single(session.Search(new EmailStoreQuery(subjectContains: "Plan")).Results).Summary;
        Assert.Equal("Plan", found.Subject);
        Assert.Null(found.HasAttachments);
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_FIELD_DAMAGED");
    }

    [Theory]
    [InlineData("posted")]
    [InlineData("delivered")]
    [InlineData("modified")]
    [InlineData("attachment")]
    public void ReportsADamagedDateThatAnotherValueReplaces(string damaged) {
        static byte[] Impossible() {
            byte[] value = Time("Date", Posted).Value;
            UInt32(value, 0, 24 * 60 * 60 * 100);
            return value;
        }
        byte[] file = Encoding.ASCII.GetBytes("original bytes");
        var builder = new NsfTestDatabase();
        Item attachment = builder.AddFile("plan.txt", file, file.Length);
        if (damaged == "attachment") Impossible().CopyTo(attachment.Value, 28);
        // The header line is intact, while the date next to it can be damaged.
        Item date = Header("PostedDate", "Date", "Mon, 2 Mar 2026 11:15:30 +0100");
        byte[] stored = damaged == "posted" ? Impossible() : Time("Date", Posted).Value;
        date = date with { Value = date.Value.Take(14).Concat(stored).Concat(date.Value.Skip(14 + date.Value[6])).ToArray() };
        date.Value[2] = 1;
        UInt16(date.Value, 6, stored.Length);
        Item delivered = Time("DeliveredDate", Posted);
        if (damaged == "delivered") Impossible().CopyTo(delivered.Value, 0);
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("Received", "Received", "by example.com; Mon, 2 Mar 2026 10:15:31 +0000"), date,
            delivered, MimePart(2, string.Empty, "Content-Type: text/plain\r\n\r\n", "Text"), attachment
        });
        byte[] database = builder.ToArray();
        if (damaged == "modified") Impossible().CopyTo(database, builder.Offsets[1] + 42);

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));

        Assert.Equal(new DateTimeOffset(Posted), item.Document.Date);
        Assert.True(item.ContentAvailability.IsPotentiallyPartial);
        Assert.Single(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_FIELD_DAMAGED");
    }

    [Fact]
    public void ReportsAnImpossibleDateButNotAMissingOne() {
        static Item Stored(uint time, uint date) {
            Item item = Time("PostedDate", Posted);
            UInt32(item.Value, 0, time);
            UInt32(item.Value, 4, date);
            return item;
        }
        Item[] missing = { Stored(0, 0), Stored(uint.MaxValue, uint.MaxValue), Stored(3600, 0xFFFFFF) };
        Item[] impossible = { Stored(24 * 60 * 60 * 100, 2440588), Stored(0, 1), Stored(0, 0xFFFFFE) };
        var builder = new NsfTestDatabase();
        foreach (Item date in missing.Concat(impossible))
            builder.AddNote(new[] { Text("Form", "Memo"), Text("From", "CN=Jane Doe/O=Example"), date });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference)).ToArray();

        Assert.All(items, item => Assert.Null(item.Document.Date));
        Assert.Equal(new[] { false, false, false, true, true, true },
            items.Select(item => item.ContentAvailability.IsPotentiallyPartial));
    }

    [Fact]
    public void UsesEachStoredFileForOneMimePart() {
        byte[] file = Encoding.ASCII.GetBytes("original bytes");
        var builder = new NsfTestDatabase();
        Item stored = builder.AddFile("plan.txt", file, file.Length);
        const string headers = "Content-Type: text/plain; name=plan.txt\r\n\r\n";
        builder.AddNote(new[] {
            Header("From", "From", "Ada <ada@example.com>"), Header("SendTo", "To", "grace@example.com"),
            MimePart(1, string.Empty, "Content-Type: multipart/mixed; boundary=part\r\n\r\n", string.Empty),
            MimePart(2, "--part\r\n", headers, "plan.txt", isStoredAsFile: true),
            MimePart(2, "\r\n--part\r\n", headers, "plan.txt", isStoredAsFile: true),
            MimePart(1, "\r\n--part--\r\n", string.Empty, string.Empty),
            new Item("Body", 0x0001, Encrypted, new byte[] { 1, 2, 3, 4 }),
            stored
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));

        Assert.Equal(new[] { "original bytes", string.Empty }, item.Document.Attachments.Select(ReadText));
        Assert.True(item.ContentAvailability.IsPotentiallyPartial);
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE");
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_MESSAGE_ENCRYPTED");
    }

    [Fact]
    public void AppliesAttachmentOptionsAndLimitsToPictures() {
        byte[] picture = { 0x89, (byte)'P', (byte)'N', (byte)'G', 5, 6 };
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("Subject", "Pictures"), Text("From", "CN=Jane Doe/O=Example"),
            RichText(Paragraph, Picture(picture, picture.Length), Paragraph, Picture(picture, picture.Length))
        });
        byte[] database = builder.ToArray();

        using (EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf")) {
            EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
            EmailStoreItem complete = session.ReadItem(reference);
            string[] names = { "picture1.png", "picture2.png" };
            Assert.Equal(names, complete.Document.Attachments.Select(attachment => attachment.FileName));
            Assert.All(complete.Document.Attachments, attachment => Assert.Equal(picture, attachment.Content));
            Assert.False(complete.ContentAvailability.IsPotentiallyPartial);

            EmailDocument metadata = session.ReadItem(reference,
                new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.All & ~EmailStoreItemReadParts.AttachmentContent }).Document;
            Assert.Equal(names, metadata.Attachments.Select(attachment => attachment.FileName));
            Assert.All(metadata.Attachments, attachment => {
                Assert.Equal(picture.Length, attachment.Length);
                Assert.Null(attachment.Content);
                Assert.Null(attachment.ContentSource);
            });

            EmailDocument streamed = session.ReadItem(reference, new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true }).Document;
            Assert.Equal(names, streamed.Attachments.Select(attachment => attachment.FileName));
            Assert.All(streamed.Attachments, attachment => {
                Assert.Null(attachment.Content);
                using Stream content = attachment.OpenContentStream();
                using var copy = new MemoryStream();
                content.CopyTo(copy);
                Assert.Equal(picture, copy.ToArray());
            });
        }
        foreach ((EmailStoreReaderOptions options, string limit) in new[] {
            (new EmailStoreReaderOptions { MaxAttachmentsPerItem = 1 }, nameof(EmailStoreReaderOptions.MaxAttachmentsPerItem)),
            (new EmailStoreReaderOptions { MaxAttachmentBytes = 5 }, nameof(EmailStoreReaderOptions.MaxAttachmentBytes)),
            (new EmailStoreReaderOptions { MaxTotalAttachmentBytes = 11 }, nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes))
        }) {
            using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(database), "mail.nsf", options);
            Assert.Equal(limit, Assert.Throws<OfficeLimitExceededException>(
                () => session.ReadItem(Assert.Single(session.EnumerateItems()))).LimitName);
        }
    }

    [Theory]
    [InlineData(null, "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE")]
    [InlineData(100, "EMAIL_STORE_NSF_RICH_TEXT_DAMAGED")]
    public void ReportsPicturesItCannotRestore(int? declaredLength, string code) {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("From", "CN=Jane Doe/O=Example"),
            RichText(Paragraph, Picture(new byte[] { 1, 2, 3, 4 }, declaredLength), TextRun(Encoding.ASCII.GetBytes("Text")))
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));

        Assert.Equal("Text", item.Document.Body.Text);
        Assert.True(item.ContentAvailability.IndeterminateParts.HasFlag(EmailStoreItemReadParts.AttachmentMetadata));
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == code);
    }

    [Fact]
    public void LimitsTheDecodedBytesOfAllFieldsTogether() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("Subject", new string('s', 600)), Text("From", new string('f', 600))
        });
        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());

        Assert.Equal(600, session.ReadItem(reference, new EmailStoreItemReadOptions { MaxDecodedPropertyBytes = 1300 }).Document.Subject!.Length);
        foreach (long limit in new[] { 500, 1000 }) {
            Assert.Throws<OfficeLimitExceededException>(
                () => session.ReadItem(reference, new EmailStoreItemReadOptions { MaxDecodedPropertyBytes = limit }));
        }
    }

    [Fact]
    public void ReportsDamagedFieldsAndAPartlyReplicatedMessage() {
        var builder = new NsfTestDatabase();
        Item recipients = TextList("SendTo", "ada@example.com", "grace@example.com");
        recipients = recipients with { Value = recipients.Value.Take(recipients.Value.Length - 3).ToArray() };
        builder.AddNote(new[] { Text("Form", "Memo"), Text("From", "CN=Jane Doe/O=Example"), recipients });
        builder.AddNote(Memo("Truncated"), status: 0x0010);
        // A date header field with seven of the eight bytes of its value.
        Item date = Header("PostedDate", "Date", "1234567");
        date.Value[2] = 1;
        builder.AddNote(new[] { Text("Form", "Memo"), Text("From", "CN=Jane Doe/O=Example"), date });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference)).ToArray();

        Assert.Equal("ada@example.com", Assert.Single(items[0].Document.Recipients).Address.Address);
        Assert.True(items[0].ContentAvailability.IsPotentiallyPartial);
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_FIELD_DAMAGED");
        Assert.True(items[1].ContentAvailability.IndeterminateParts.HasFlag(EmailStoreItemReadParts.AttachmentMetadata));
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_MESSAGE_TRUNCATED");
        Assert.Null(items[2].Document.Date);
        Assert.True(items[2].ContentAvailability.IsPotentiallyPartial);
    }

    // Both structures are small in the file but would expand to gigabytes when every entry refers to the same bytes.
    [Theory]
    [InlineData("pages", "more pages")]
    [InlineData("names", "names overlap")]
    public void RefusesAnIndexThatRepeatsTheSameData(string structure, string reason) {
        var builder = new NsfTestDatabase();
        builder.AddNote(Memo("Text"));
        byte[] database = builder.ToArray();
        if (structure == "pages") {
            UInt32(database, 4 * 256 + 70, 500);
        } else {
            int block = 256 * (int)System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(database.AsSpan(628));
            int fields = (int)System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(database.AsSpan(block + 26));
            for (int index = 0; index < fields; index++) {
                UInt32(database, block + 78 + 10 * index, 0);
                UInt16(database, block + 82 + 10 * index, 20);
            }
        }

        var exception = Assert.Throws<OfficeInvalidFileException>(() => EmailStoreSession.Open(new MemoryStream(database), "mail.nsf"));

        Assert.Contains(reason, exception.Message);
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
    [InlineData(20u, 0u, "version 20 is not supported")]
    [InlineData(51u, 0u, "version 51 is not supported")]
    [InlineData(54u, 0u, "version 54 is not supported")]
    [InlineData(56u, 0u, "version 56 is not supported")]
    [InlineData(43u, 0x81010000u, "encrypted")]
    public void RefusesDatabasesItCannotReadWithTheReason(uint version, uint trailer, string reason) {
        var builder = new NsfTestDatabase { Version = version, EncryptionTrailer = trailer };
        builder.AddNote(Memo("Hidden"));

        var exception = Assert.Throws<OfficeInvalidFileException>(
            () => EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf"));

        Assert.Contains(reason, exception.Message);
    }

    [Theory]
    [InlineData(43u, false)]
    [InlineData(52u, false)]
    [InlineData(53u, true)]
    [InlineData(55u, true)]
    public void SaysWhichVersionsWereNotCheckedOnMail(uint version, bool expected) {
        var builder = new NsfTestDatabase { Version = version };
        uint message = builder.AddNote(Received("Plan"));
        builder.AddFolder("($Inbox)", new[] { message });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");

        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        Assert.Equal("Plan", session.ReadItem(reference).Document.Subject);
        Assert.Equal("Inbox", Assert.Single(session.Folders).Name);
        EmailStoreDiagnostic[] found = session.Diagnostics.Where(item => item.Code == "EMAIL_STORE_NSF_VERSION_WITHOUT_MAIL_CHECK").ToArray();
        Assert.Equal(expected ? 1 : 0, found.Length);
        Assert.All(found, item => Assert.Equal(OfficeDiagnosticSeverity.Information, item.Severity));
        Assert.All(found, item => Assert.Contains("version " + version.ToString(CultureInfo.InvariantCulture), item.Message));
    }

    [Fact]
    public void ReadsADatabaseWithoutANoteIndexInTheSuperblock() {
        var builder = new NsfTestDatabase { HasIndexInSuperblock = false };
        builder.AddNote(Received("Plan"));

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");

        Assert.Equal("Plan", session.ReadItem(Assert.Single(session.EnumerateItems())).Document.Subject);
    }

    [Fact]
    public void ShowsAFolderThatWasNeverUsedAsEmpty() {
        var builder = new NsfTestDatabase();
        builder.AddNote(Received("Plan"));
        builder.AddView("Projects", "FY");

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");

        Assert.Equal(new[] { ("Projects", (int?)0), ("mail", 1) }, session.Folders.Select(item => (item.Name, item.ItemCount)));
        Assert.DoesNotContain(session.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_FOLDER_UNREADABLE");
    }

    [Theory]
    [InlineData(68, true)]
    [InlineData(60, false)]
    public void ReadsABodyWithUnusedSpaceForASecondHeader(int unusedLength, bool isRead) {
        var builder = new NsfTestDatabase();
        builder.AddNote(Received("Plan"), hasSeparateContent: true, unusedLength: unusedLength);

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");

        Assert.Equal(isRead ? new[] { "Text" } : Array.Empty<string>(),
            session.EnumerateItems().Select(reference => session.ReadItem(reference).Document.Body.Text));
        Assert.Equal(!isRead, session.Diagnostics.Any(item => item.Code == "EMAIL_STORE_NSF_NOTE_UNREADABLE"));
    }

    [Theory]
    [InlineData(true, false, true, 1)]
    [InlineData(false, false, true, 1)]
    [InlineData(false, true, true, 1)]
    [InlineData(false, false, false, 0)]
    public void ReportsAFileIconWithoutAnEndAndKeepsTheNextPicture(bool hasEnd, bool isInNextParagraph, bool hasPicture, int pictures) {
        byte[] content = { (byte)'G', (byte)'I', (byte)'F', (byte)'8', (byte)'9', (byte)'a' };
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] {
            Text("Form", "Memo"), Text("Subject", "Plan"), Time("DeliveredDate", Posted),
            RichText(Paragraph, FileIcon(hasEnd), isInNextParagraph ? Paragraph : Array.Empty<byte>(),
                hasPicture ? Picture(content, content.Length) : Array.Empty<byte>())
        });

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));

        Assert.Equal(Enumerable.Repeat(content, pictures), item.Document.Attachments.Select(attachment => attachment.Content!));
        Assert.Equal(!hasEnd, item.ContentAvailability.IsPotentiallyPartial);
        Assert.Equal(hasEnd ? 0 : 1, session.Diagnostics.Count(diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_RICH_TEXT_DAMAGED"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReportsAMessageWhoseTextIsInItsStoredForm(bool hasBody) {
        Item text = RichText(Paragraph, TextRun(Encoding.ASCII.GetBytes("Text")));
        var builder = new NsfTestDatabase();
        IEnumerable<Item> items = new[] {
            Text("Subject", "Approved"), Text("From", "CN=Jane Doe/O=Example"), Time("DeliveredDate", Posted),
            TextList("$TITLE", "Approved Mail", "MailApproved"), text with { Name = "$Body" }
        };
        builder.AddNote(hasBody ? items.Append(text) : items);

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToArray()), "mail.nsf");
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        EmailStoreItem item = session.ReadItem(reference);

        Assert.Equal(hasBody ? "Text" : null, item.Document.Body.Text);
        Assert.Equal(!hasBody, item.ContentAvailability.IsPotentiallyPartial);
        Assert.Equal(hasBody ? false : null, session.ReadSummary(reference).HasAttachments);
        EmailStoreDiagnostic[] found = session.Diagnostics.Where(diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_STORED_FORM").ToArray();
        Assert.Equal(hasBody ? 0 : 1, found.Length);
        Assert.All(found, diagnostic => Assert.Contains("\"Approved Mail\"", diagnostic.Message));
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
        var richText = new NsfTestDatabase();
        richText.AddNote(Memo("Rich text").Append(TextList("SendTo", "ada@example.com", "grace@example.com"))
            .Append(RichText(Paragraph, Picture(new byte[] { 1, 2, 3, 4 }, 4))), inBucket: true);
        var folders = new NsfTestDatabase();
        // One chunk with the letter a, repeated three times.
        Item file = folders.AddFile("letters.txt", new byte[] { 5, 0, 0, 0, 4, 0, 0, 0, 5, 0, 0x30, 0xC0, 0x07, 0xFF, 0xFE }, 4, compression: 2);
        uint message = folders.AddNote(Memo("Filed").Append(file));
        folders.AddFolder("($Inbox)", new[] { message });
        folders.AddFolder("Work\\Projects", new[] { message, message + 4 });
        byte[][] originals = { CreateMimeDatabase(inBucket: true), richText.ToArray(), folders.ToArray() };
        var random = new Random(20260302);
        for (int round = 0; round < 1200; round++) {
            byte[] original = originals[round / 4 % 3];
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

    private static IEnumerable<Item> Received(string subject) => Memo(subject).Append(Time("DeliveredDate", Posted));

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

    private static string ReadText(EmailAttachment attachment) {
        using Stream content = attachment.OpenContentStream();
        using var reader = new StreamReader(content, Encoding.ASCII);
        return reader.ReadToEnd();
    }

    private static string Sha1(byte[] bytes) {
        using SHA1 hash = SHA1.Create();
        return string.Concat(hash.ComputeHash(bytes).Select(value => value.ToString("x2", CultureInfo.InvariantCulture)));
    }
}
