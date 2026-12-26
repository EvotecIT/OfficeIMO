using OfficeIMO.Email.Store.Tests.Olm;
using OfficeIMO.Email.Tests;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreOriginalMessageTests {
    // Spacing, folding and header order that a regenerated message would not keep.
    private const string First = "X-Odd:   spaced \nSubject: First\n\tfolded\nTo:a@example.com\n\nBody  \nlast line without an ending";
    private const string Second = "Subject: Second\nStatus: RO\n\nText\n";

    [Theory]
    [InlineData(MboxVariant.Mboxo, ">From a\n>>From b\n", "From a\n>>From b\n")]
    [InlineData(MboxVariant.Mboxrd, ">From a\n>>From b\n", "From a\n>From b\n")]
    [InlineData(MboxVariant.Auto, ">From a\n>>From b\n", "From a\n>From b\n")]
    public void MboxMessagesLoseOnlyWhatTheMailboxAdded(MboxVariant variant, string stored, string original) {
        foreach (string lineEnding in new[] { "\n", "\r\n" }) {
            byte[] Bytes(string text) => Encoding.ASCII.GetBytes(text.Replace("\n", lineEnding));
            byte[] source = Bytes("From a@example.com Mon Mar  2 10:00:00 2026\n" + First + "\n" + stored + "\n" +
                // A forwarding tool left the separator of an earlier mailbox above the headers.
                "From b@example.com Mon Mar  2 11:00:00 2026\n>From c@example.com Mon Mar  2 09:00:00 2026\n" +
                ">From - Mon Mar  2 08:00:00 2026\n>From d@example.com 2026-03-02T07:00:00+01:00\n>From old@example.com (forwarded) Mon Mar  2 07:30:00 2026\n>From e Mon Mar  2 06:00:00 2026 remote from host\n" + Second);
            using EmailStore session = EmailStore.Open(new MemoryStream(source), "mail.mbox", new EmailStoreReaderOptions { MboxVariant = variant });

            Assert.Equal(new[] { Bytes(First + "\n" + original), Bytes(Second) }, session.EnumerateItems().Select(item => Read(session, item)!));
        }
    }

    [Theory]
    [InlineData("From quoted\nSubject: quotation\n\nbody\n")]
    [InlineData("From now on we meet at 2026-03-02T10:00:00+01:00\nSubject: quotation\n\nbody\n")]
    [InlineData("From now on (we agreed) we meet at 2026-03-02T10:00:00+01:00\nSubject: quotation\n\nbody\n")]
    [InlineData("From a@example.com (Mon Mar  2 10:00:00 2026)\nSubject: quotation\n\nbody\n")]
    [InlineData("From a@example.com 2026-03-02\nSubject: quotation\n\nbody\n")]
    [InlineData("From a@example.com 2026-03-02T10:00:00+01:00\nand more text\n")]
    [InlineData("From a@example.com\nSubject: quotation\n\nbody\n")]
    [InlineData("From a@example.com Mon Mar  2 10:00:00 2026\nBEGIN:VCARD\nVERSION:3.0\nEND:VCARD\n")]
    [InlineData("From a@example.com Mon Mar  2 10:00:00 2026\nand more text\n")]
    public void AnEscapedFirstLineOfTheBodyIsKept(string message) {
        byte[] source = Encoding.ASCII.GetBytes("From a@example.com Mon Mar  2 11:00:00 2026\n>" + message);
        using EmailStore session = EmailStore.Open(new MemoryStream(source), "mail.mbox");

        Assert.Equal(message, Encoding.ASCII.GetString(Read(session, Assert.Single(session.EnumerateItems()))!));
    }

    [Fact]
    public void DirectoriesReturnTheStoredMessageOfEveryFormat() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-original-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(Path.Combine(root, "cur"));
            byte[] first = Encoding.ASCII.GetBytes(First);
            File.WriteAllBytes(Path.Combine(root, "cur", "1.host"), first);
            File.WriteAllBytes(Path.Combine(root, "2.emlx"), Emlx(first));
            File.WriteAllBytes(Path.Combine(root, "3.partial.emlx"), Emlx(first));
            Directory.CreateDirectory(Path.Combine(root, "archive.mbox"));
            File.WriteAllBytes(Path.Combine(root, "archive.mbox", "mbox"), Encoding.ASCII.GetBytes("From - Mon Mar  2 10:00:00 2026\n" + Second));
            using EmailStore session = EmailStore.Open(root);

            Dictionary<string, byte[]?> messages = session.EnumerateItems().ToDictionary(
                item => (string)session.ReadItem(item).Document.Properties["EmailStore:RelativePath"]!, item => Read(session, item));

            Assert.Equal(4, messages.Count);
            Assert.Equal(first, messages["cur/1.host"]);
            Assert.Equal(first, messages["2.emlx"]);
            Assert.Null(messages["3.partial.emlx"]);
            Assert.Equal(Encoding.ASCII.GetBytes(Second), messages["archive.mbox/mbox"]);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ZimbraReturnsMessagesAndNotTheOtherItems() {
        byte[] message = Encoding.ASCII.GetBytes(First);
        byte[] archive = new ZimbraExportBuilder().Folder(2, "Inbox", view: 5).Folder(7, "Contacts", view: 6)
            .Item(5, 257, "Inbox/0000000257-First.eml", message, new Dictionary<string, object?> { ["folder_id"] = 2, ["subject"] = "First" })
            .Item(6, 258, "Contacts/0000000258-Ann.vcf", Encoding.ASCII.GetBytes("BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ann\r\nN:;Ann;;;\r\nEND:VCARD\r\n"),
                new Dictionary<string, object?> { ["folder_id"] = 7 })
            .ToTgz();
        using EmailStore session = EmailStore.Open(new MemoryStream(archive), "ann.tgz");

        EmailStoreItemReference[] items = session.EnumerateItems().ToArray();

        Assert.Equal(2, items.Length);
        Assert.Equal(message, Assert.Single(items.Select(item => Read(session, item)).Where(bytes => bytes != null)));
    }

    [Fact]
    public void DbxReturnsTheMessageFromItsFragments() {
        using EmailStore session = EmailStore.Open(new MemoryStream(DbxStoreReaderTests.CreateDatabase()), "Inbox.dbx");

        byte[] message = Read(session, session.EnumerateItems().First())!;

        EmailDocument document = EmailDocument.Load(message);
        Assert.Equal("Archived receipt", document.Subject);
        Assert.Contains(new string('a', 600), document.Body.Text);
        Assert.Equal("proof.txt", Assert.Single(document.Attachments).FileName);
    }

    [Fact]
    public void AStoreOfFieldsHasNoOriginalMessage() {
        using var builder = new OlmTestArchiveBuilder();
        byte[] archive = builder.AddText("Local/Inbox/items.xml",
            "<emails><email><OPFMessageCopySubject>A</OPFMessageCopySubject></email></emails>").Build();
        foreach ((string name, byte[] source, int items) in new[] {
            ("archive.olm", archive, 1), ("calendar.nsf", NsfSampleDatabases.CreateRepeatingMeeting().ToArray(), 1),
            ("names.nsf", NsfSampleDatabases.CreateAddressBook().ToArray(), 4)
        }) {
            using EmailStore session = EmailStore.Open(new MemoryStream(source), name);

            Assert.Equal(new byte[items][], session.EnumerateItems().Select(item => Read(session, item)));
        }
    }

    [Theory]
    [InlineData("mail.mbox")]
    [InlineData("mail.emlx")]
    public void AChangedSourceIsRefused(string name) {
        byte[] message = Encoding.ASCII.GetBytes(First);
        byte[] source = name == "mail.emlx" ? Emlx(message) : Encoding.ASCII.GetBytes("From - Mon Mar  2 10:00:00 2026\n" + First);
        using var input = new MemoryStream(source);
        using EmailStore session = EmailStore.Open(input, name);
        EmailStoreItemReference item = Assert.Single(session.EnumerateItems());
        Assert.Equal(message, Read(session, item));

        source[Array.LastIndexOf(source, (byte)'B')] = (byte)'b';

        Assert.Throws<InvalidDataException>(() => session.TryReadOriginalMessage(item, out _));
    }

    private static byte[]? Read(EmailStore session, EmailStoreItemReference item) {
        Assert.Equal(session.TryReadOriginalMessage(item, out byte[]? message), message != null);
        return message;
    }

    private static byte[] Emlx(byte[] message) => Encoding.ASCII.GetBytes(message.Length + "\n").Concat(message)
        .Concat(Encoding.ASCII.GetBytes("<plist version=\"1.0\"><dict><key>flags</key><integer>1</integer></dict></plist>")).ToArray();
}
