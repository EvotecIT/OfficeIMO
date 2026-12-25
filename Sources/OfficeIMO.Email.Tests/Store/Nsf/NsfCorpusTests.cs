using System.Globalization;
using System.Security.Cryptography;
using OfficeIMO.Email.Store;
using OfficeIMO.Email.Store.Tests;

namespace OfficeIMO.Email.Tests;

/// <summary>Reads databases made by Notes and Domino. Docs/officeimo.email-nsf-design.md says where they come from.</summary>
public sealed class NsfCorpusTests {
    private const string Corpus = "OFFICEIMO_EMAIL_NSF_CORPUS";

    // The senders signed the content of these messages. The hashes are those of the text whose body hash matched the
    // bh value of the DKIM-Signature field in the same message.
    [EnvironmentFact(Corpus, requireDirectory: true)]
    public void MatchesTheContentThatTheSendersSigned() {
        using (EmailStoreSession session = Open("SampleNSF.nsf", "0d71b76912ed8f448394ea9d2f77d93d5e2dc43465425f3b62b677f67340c03b")) {
            EmailBody body = Read(session, "nsf:item:000014c6").Body;
            Assert.Equal("b47b9600021f2bbf82ff57ba81715a65280e6fbd2a274c4f8730e74da186d698", Hash(body.Text!));
            Assert.Equal("097ddbc512c73b78467e8f50a0f7cc410e58aad09ddb81e84e68ddff8345e33f", Hash(body.Html!));
        }
        using (EmailStoreSession session = Open("sample.nsf", "b30cafe86aa44446159b5e4ab3b0e2d1bdcab70a56e4835ba6f8ae73c1b06f90")) {
            EmailDocument first = Read(session, "nsf:item:0000111a");
            Assert.Equal("Test mail with 2 attchments", first.Subject);
            Assert.Equal("eb54356b0f477b86e3e7a09c841c7e3230b6f0f3ce319806c9892ac67c595935", Hash(first.Body.Text!));
            Assert.Equal("8d953764cddc5aa437f4f9eee095d4d15f70aaa9cfa875a2144b6c50a1da8623", Hash(first.Body.Html!));
            Assert.Equal(new[] { "test-attachment.txt", "test-attachment2.txt" }, first.Attachments.Select(item => item.FileName));
            Assert.All(first.Attachments, item => Assert.Equal("1234567890", Encoding.ASCII.GetString(item.Content!)));

            EmailDocument second = Read(session, "nsf:item:0000111e");
            Assert.Equal("76c792047689e2c875aa2947659c01473db0e72299bda34851af653fe98fcfc4", Hash(second.Body.Html!));
            Assert.Equal("1234567890", Encoding.ASCII.GetString(Assert.Single(second.Attachments).Content!));
        }
    }

    [EnvironmentFact(Corpus, requireDirectory: true)]
    public void ReadsEveryMessageCompletely() {
        ReadCompletely("SampleNSF.nsf", "0d71b76912ed8f448394ea9d2f77d93d5e2dc43465425f3b62b677f67340c03b", 45);
        ReadCompletely("sample.nsf", "b30cafe86aa44446159b5e4ab3b0e2d1bdcab70a56e4835ba6f8ae73c1b06f90", 2);
    }

    private static void ReadCompletely(string file, string hash, int count) {
        using EmailStoreSession session = Open(file, hash);
        EmailStoreItemReference[] references = session.EnumerateItems().ToArray();
        Assert.Equal(count, references.Length);
        foreach (EmailStoreItemReference reference in references) {
            EmailStoreItemSummary summary = session.ReadSummary(reference);
            EmailStoreItem item = session.ReadItem(reference);
            Assert.NotNull(item.Document.From?.Address);
            Assert.NotNull(item.Document.Date);
            Assert.Equal(item.Document.Date, summary.SentAt);
            Assert.Equal(item.Document.Subject, summary.Subject);
            Assert.Equal(item.Document.Attachments.Count > 0, summary.HasAttachments);
            Assert.False(string.IsNullOrEmpty(item.Document.Body.Text ?? item.Document.Body.Html));
            Assert.All(item.Document.Attachments, attachment => Assert.Equal(attachment.Length, attachment.Content!.Length));
            Assert.False(item.ContentAvailability.IsPotentiallyPartial);
        }
        Assert.DoesNotContain(session.Diagnostics, diagnostic =>
            diagnostic.Code.StartsWith("EMAIL_STORE_NSF_", StringComparison.Ordinal) &&
            diagnostic.Severity != OfficeDiagnosticSeverity.Information);
    }

    // An analysis of the view index, which has the rows of each folder apart from the lists that the reader uses, gave the
    // same messages.
    [EnvironmentFact(Corpus, requireDirectory: true)]
    public void ListsTheMessagesInTheirFolders() {
        CheckFolders("SampleNSF.nsf", "0d71b76912ed8f448394ea9d2f77d93d5e2dc43465425f3b62b677f67340c03b", "Inbox 45, Drafts 0, Sent 0, Junk 0, Trash 0, Parus 0");
        CheckFolders("sample.nsf", "b30cafe86aa44446159b5e4ab3b0e2d1bdcab70a56e4835ba6f8ae73c1b06f90", "Inbox 2, Drafts 0, Sent 0, Junk 0, Trash 0");
        CheckFolders("SignedMail.nsf", "06aca6944ef7d6d04af8fc43e734a24e06effe0dde6217f0d72fd5d4281e2a8e", "Inbox 2, Drafts 0, Sent 0, Junk 0, Trash 0, Drafts 0, Sent Items 0");
        CheckFolders("admin.nsf", "fb48fb483a738593f4da7a27f1a6e3eae6e0d351ea6a748f120aabab48bb53c2", "Inbox 1, Drafts 0, Sent 0, Junk 0, Trash 0");
    }

    private static void CheckFolders(string file, string hash, string expected) {
        using EmailStoreSession session = Open(file, hash);

        Assert.Equal(expected, string.Join(", ", session.Folders.Select(folder => folder.Name + " " + folder.ItemCount)));
        Assert.All(session.EnumerateItems(), reference => Assert.Equal(new[] { "Inbox" },
            session.ReadItem(reference).Document.Properties["Nsf:Folders"]));
        Assert.DoesNotContain(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_FOLDER_UNREADABLE");
    }

    // One of the 18 documents of this ODS 52 database is in the folder.
    [EnvironmentFact(Corpus, requireDirectory: true)]
    public void FindsTheDocumentInAFolderOfAnApplication() {
        string path = Verify("jnx-sample.nsf", "2976eb426639692b2058c6ac469135db345a514bd1025d773686d5a0652a0e1f");
        using FileStream stream = File.OpenRead(path);
        var database = new NsfDatabase(new NsfSource(stream), _ => Assert.Fail("The index is damaged."), default);
        var folders = new NsfFolderIndex(database, new EmailStoreReaderOptions());
        var documents = new Dictionary<uint, EmailStoreSpecialFolderKind>();
        foreach (uint identifier in database.EnumerateIdentifiers(() => Assert.Fail("The index is damaged."), default)) {
            NsfNote? note = NsfNote.Open(database, identifier, default);
            if (note is { IsDeleted: false, IsView: true }) folders.AddDesign(note, default);
            if (note is { IsDeleted: false, IsDocument: true }) documents.Add(identifier, EmailStoreSpecialFolderKind.Unknown);
        }
        folders.Build(documents, "Documents", default);

        Assert.Equal(18, documents.Count);
        Assert.Equal(new uint[] { 0x926 }, documents.Keys.Where(identifier => folders.FolderPaths(identifier).Length > 0));
        Assert.Equal(new[] { "Backup Role for Student" }, folders.FolderPaths(0x926));
    }

    // The only ODS 52 mail database among the samples. Its attachment has LZ1 compression and consists of zero bytes.
    [EnvironmentFact(Corpus, requireDirectory: true)]
    public void ReadsMailWithAnLz1AttachmentFromOds52() {
        using EmailStoreSession session = Open("admin.nsf", "fb48fb483a738593f4da7a27f1a6e3eae6e0d351ea6a748f120aabab48bb53c2");
        EmailStoreItem item = session.ReadItem(Assert.Single(session.EnumerateItems()));

        EmailAttachment attachment = Assert.Single(item.Document.Attachments);
        Assert.Equal("intro.c", attachment.FileName);
        Assert.Equal(new byte[6034], attachment.Content);
        Assert.NotNull(item.Document.Date);
        Assert.Equal("this is a test file, contains two attachments as below:", item.Document.Body.Text);
        Assert.False(item.ContentAvailability.IsPotentiallyPartial);
    }

    // This database has no mail. Its documents show whether ODS 52 and Notes rich text are read without a gap.
    [EnvironmentFact(Corpus, requireDirectory: true)]
    public void ReadsTheRichTextOfAnOds52Database() {
        string path = Verify("apiref.nsf", "fecd9d84c31fdfe8fd70d07c6789356ac6d84031098217977b78e1281eba30b8");
        using FileStream stream = File.OpenRead(path);
        var database = new NsfDatabase(new NsfSource(stream), _ => Assert.Fail("The index is damaged."), default);
        int documents = 0;
        var images = new List<NsfRichTextImage>();
        string? description = null;
        foreach (uint identifier in database.EnumerateIdentifiers(() => Assert.Fail("The index is damaged."), default)) {
            NsfNote? note = NsfNote.Open(database, identifier, default);
            if (note == null) continue;
            note.LoadItems(default);
            if (note.IsDocument) documents++;
            var fields = new NsfFields(note, int.MaxValue, default);
            foreach (string name in note.Items.Where(item => item.Field.Type == NsfItemType.Composite).Select(item => item.Name).Distinct()) {
                var text = new NsfRichText(int.MaxValue);
                foreach (NsfNote.NsfItemEntry item in fields.Named(name)) {
                    NsfValue value = fields.Read(item);
                    if (value.Type == NsfItemType.Composite) text.Append(value, default);
                }
                string content = text.GetText();
                Assert.False(text.IsDamaged);
                Assert.False(text.HasUnknownCharacters);
                images.AddRange(text.Images);
                if (name == "LongDesc" && fields.Text("Name") == "NIFGetIDTableExtended") description = content;
            }
        }
        Assert.Equal(2629, documents);
        Assert.Equal(new[] { "image/jpeg", "image/jpeg" }, images.Select(image => image.ContentType));
        Assert.StartsWith("Add all notes of given collection into an ID Table.", description);
    }

    private static EmailStoreSession Open(string file, string hash) => EmailStoreSession.Open(Verify(file, hash));

    private static string Verify(string file, string hash) {
        string path = Path.Combine(Environment.GetEnvironmentVariable(Corpus)!, file);
        using SHA256 algorithm = SHA256.Create();
        using FileStream stream = File.OpenRead(path);
        Assert.Equal(hash, ToHex(algorithm.ComputeHash(stream)));
        return path;
    }

    private static EmailDocument Read(EmailStoreSession session, string id) =>
        session.ReadItem(session.EnumerateItems().Single(reference => reference.Id.Value == id)).Document;

    private static string Hash(string text) {
        using SHA256 algorithm = SHA256.Create();
        return ToHex(algorithm.ComputeHash(Encoding.UTF8.GetBytes(text)));
    }

    private static string ToHex(byte[] bytes) =>
        string.Concat(bytes.Select(value => value.ToString("x2", CultureInfo.InvariantCulture)));
}
