using OfficeIMO.Email.Store.Tests.Olm;
using OfficeIMO.Email.Tests;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>What a session promises for every kind of store, whichever reader is behind it.</summary>
public sealed class EmailStoreFormatContractTests : IDisposable {
    private const string Payload = "Original";
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-store-formats-" + Guid.NewGuid().ToString("N"));

    public EmailStoreFormatContractTests() => Directory.CreateDirectory(_root);

    public void Dispose() => Directory.Delete(_root, recursive: true);

    public static TheoryData<string> Formats => new TheoryData<string> {
        "mbox", "olm", "emlx", "dbx", "tgz", "nsf", "pst", "maildir", "mbox-tree"
    };

    [Theory]
    [MemberData(nameof(Formats))]
    public void AnItemReadByAProgressCallbackKeepsItsAttachments(string format) {
        using EmailStoreSession session = EmailStoreSession.Open(CreateStore(format));
        EmailStoreItemReference first = session.EnumerateItems().First();
        var streaming = new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true };
        var read = new List<EmailStoreItem>();
        var progress = new CallbackProgress(() => {
            if (read.Count < 2) read.Add(session.ReadItem(first, streaming));
        });

        session.SaveAsPst(Path.Combine(_root, "out.pst"),
            new EmailStorePstConversionOptions { LossPolicy = OfficeLossPolicy.Report, Progress = progress });

        Assert.Equal(2, read.Count);
        Assert.All(read, item => {
            using Stream content = Assert.Single(item.Document.Attachments).ContentSource!.OpenRead();
            Assert.True(content.ReadByte() >= 0);
        });
    }

    [Fact]
    public void AnExportSharesTheAttachmentLimitWithTheItemsReadBefore() {
        string path = CreateStore("mbox");
        var streaming = new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true };
        // The size of the source is the larger limit, so this many reads leave no room for one more attachment.
        using EmailStoreSession session = EmailStoreSession.Open(path,
            new EmailStoreReaderOptions { MaxAttachmentBytes = 8, MaxTotalAttachmentBytes = 8 });
        EmailStoreItemReference first = session.EnumerateItems().First();
        for (long left = new FileInfo(path).Length; left >= Payload.Length; left -= Payload.Length) session.ReadItem(first, streaming);
        Assert.Equal(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes),
            Assert.Throws<OfficeLimitExceededException>(() => session.ReadItem(first, streaming)).LimitName);

        EmailStorePstConversionReport report = session.SaveAsPst(Path.Combine(_root, "out.pst"),
            new EmailStorePstConversionOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Equal((0, 2), (report.ConvertedItems, report.SkippedItems));
    }

    [Theory]
    [MemberData(nameof(Formats))]
    public void IdentifiersOfAnotherStoreAreNotFound(string format) {
        using EmailStoreSession session = EmailStoreSession.Open(CreateStore(format));
        EmailStoreItemReference known = session.EnumerateItems().First();

        foreach (string id in new[] { "elsewhere", "pst:0000FFE2" }) {
            var folder = new EmailStoreFolderId(id);
            var item = new EmailStoreItemReference(id, known.FolderId.Value, isAssociated: false, isOrphaned: false);
            Assert.Throws<KeyNotFoundException>(() => session.EnumerateItems(EmailStoreEnumerationOptions.ForFolder(folder)).Any());
            Assert.Throws<KeyNotFoundException>(() => session.SearchPage(new EmailStoreTableQuery(folderId: folder)));
            Assert.Throws<KeyNotFoundException>(() => session.ReadSummary(item));
            Assert.Throws<KeyNotFoundException>(() => session.ReadItem(item));
        }
    }

    [Theory]
    [MemberData(nameof(Formats))]
    public void NoFormatKeepsMoreItemsInMemoryThanTheLimit(string format) {
        string path = CreateStore(format);
        var options = new EmailStoreReaderOptions { MaxItemCount = 1, RetainAttachmentContent = false };
        if (format == "emlx") {
            using EmailStoreSession single = EmailStoreSession.Open(path, options);
            Assert.Single(single.ReadAll().Store.Folders.SelectMany(folder => folder.Items));
            return;
        }
        OfficeLimitExceededException error;
        if (format == "pst") {
            // Only this format has an index in the file, so its items can be read one by one without a list of all of them.
            using EmailStoreSession session = EmailStoreSession.Open(path, options);
            Assert.Equal(2, session.EnumerateItems().Count());
            error = Assert.Throws<OfficeLimitExceededException>(() => session.ReadAll());
        } else {
            error = Assert.Throws<OfficeLimitExceededException>(() => EmailStoreSession.Open(path, options));
        }
        Assert.Equal((OfficeLimitOwners.EmailStore, nameof(EmailStoreReaderOptions.MaxItemCount), 2L, 1L),
            (error.Owner, error.LimitName, error.Actual, error.Limit));
    }

    /// <summary>Creates a store with two messages, or one where the format holds no more. The first has an attachment.</summary>
    private string CreateStore(string format) {
        string path = Path.Combine(_root, "Inbox." + format);
        switch (format) {
            case "mbox": File.WriteAllBytes(path, Mbox()); break;
            case "emlx": File.WriteAllBytes(path, Encoding.ASCII.GetBytes(Message().Length + "\n" + Message())); break;
            case "dbx": File.WriteAllBytes(path, DbxStoreReaderTests.CreateDatabase()); break;
            case "tgz":
                File.WriteAllBytes(path, new ZimbraExportBuilder().Folder(2, "Inbox")
                    .Item(5, 257, "Inbox/1.eml", Encoding.ASCII.GetBytes(Message()), new Dictionary<string, object?> { ["folder_id"] = 2 })
                    .Item(5, 258, "Inbox/2.eml", Encoding.ASCII.GetBytes(Message()), new Dictionary<string, object?> { ["folder_id"] = 2 }).ToTgz());
                break;
            case "olm": {
                const string email = "<email><OPFMessageCopySubject>Message</OPFMessageCopySubject><OPFMessageCopyAttachmentList>" +
                    "<messageAttachment OPFAttachmentName='payload.bin' OPFAttachmentURL='Local/attachment' /></OPFMessageCopyAttachmentList></email>";
                using var builder = new OlmTestArchiveBuilder();
                File.WriteAllBytes(path, builder.AddText("Local/Inbox/items.xml", "<emails>" + email + email + "</emails>")
                    .AddText("Local/attachment", Payload).Build());
                break;
            }
            case "nsf": {
                var builder = new NsfTestDatabase();
                for (int index = 0; index < 2; index++) {
                    builder.AddNote(new[] {
                        NsfTestDatabase.Header("From", "From", "a@example.com"),
                        NsfTestDatabase.MimePart(2, string.Empty, "Content-Type: application/octet-stream; name=payload.bin\r\n\r\n", Payload)
                    });
                }
                File.WriteAllBytes(path, builder.ToArray());
                break;
            }
            case "pst": {
                using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
                EmailStoreFolderId folder = writer.AddFolder("Inbox");
                for (int index = 0; index < 2; index++) writer.AddItem(folder, EmailDocument.Load(Encoding.ASCII.GetBytes(Message())));
                writer.Complete();
                break;
            }
            case "maildir":
                foreach (string name in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(path, name));
                File.WriteAllText(Path.Combine(path, "new", "1.example"), Message());
                File.WriteAllText(Path.Combine(path, "new", "2.example"), Message());
                break;
            case "mbox-tree":
                Directory.CreateDirectory(Path.Combine(path, "Inbox.mbox"));
                File.WriteAllBytes(Path.Combine(path, "Inbox.mbox", "mbox"), Mbox());
                break;
            default: throw new ArgumentOutOfRangeException(nameof(format));
        }
        return path;
    }

    private static byte[] Mbox() => Encoding.ASCII.GetBytes(string.Concat(Enumerable.Repeat(
        "From a@example.com Mon Jan  5 09:30:00 2026\r\n" + Message() + "\r\n", 2)));

    private static string Message() => "From: a@example.com\r\nSubject: Message\r\nMIME-Version: 1.0\r\n" +
        "Content-Type: multipart/mixed; boundary=part\r\n\r\n--part\r\nContent-Type: text/plain\r\n\r\nBody\r\n" +
        "--part\r\nContent-Type: application/octet-stream\r\nContent-Disposition: attachment; filename=payload.bin\r\n\r\n" +
        Payload + "\r\n--part--\r\n";

    private sealed class CallbackProgress : IProgress<OfficeProgress> {
        private readonly Action _action;
        internal CallbackProgress(Action action) => _action = action;
        public void Report(OfficeProgress value) => _action();
    }
}
