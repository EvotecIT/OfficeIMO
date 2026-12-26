using OfficeIMO.Email.Store.Tests.Olm;
using OfficeIMO.Email.Tests;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>Reading one item from a file notices a changed file without reading the complete file again.</summary>
public sealed class EmailStoreSourceCheckTests : IDisposable {
    private static readonly DateTime Written = new DateTime(2026, 1, 5, 9, 30, 0, DateTimeKind.Utc);
    private readonly string _path = Path.Combine(Path.GetTempPath(), "officeimo-source-check-" + Guid.NewGuid().ToString("N"));

    public void Dispose() {
        if (Directory.Exists(_path)) Directory.Delete(_path, recursive: true);
        else File.Delete(_path);
    }

    [Theory]
    [InlineData("mbox", 1)]
    [InlineData("olm", 1)]
    [InlineData("dbx", 1)]
    [InlineData("emlx", 3)] // The file is one message, so its content is read for the item and for the original.
    public void ReadingOneItemDoesNotReadTheCompleteFile(string format, int maximumPasses) {
        using CountingFile file = Create(format, Written);
        using EmailStore session = EmailStore.Open(file, "mail." + format);
        EmailStoreItemReference item = session.EnumerateItems().First();
        file.BytesRead = 0;

        session.ReadSummary(item);
        session.ReadItem(item);
        session.TryReadOriginalMessage(item, out _);

        Assert.True(file.BytesRead < file.Length * maximumPasses, $"{file.BytesRead} bytes were read from a {file.Length}-byte file.");
    }

    [Theory]
    [InlineData("mbox", false)]
    [InlineData("olm", false)]
    [InlineData("dbx", false)]
    [InlineData("emlx", false)]
    [InlineData("mbox", true)]
    [InlineData("dbx", true)]
    [InlineData("emlx", true)]
    public void AFileWrittenAfterOpeningIsRefused(string format, bool original) {
        using CountingFile file = Create(format, Written);
        using EmailStore session = EmailStore.Open(file, "mail." + format);
        EmailStoreItemReference item = session.EnumerateItems().First();
        Read();

        ChangeOneByte();

        Assert.Throws<InvalidDataException>(Read);
        // The session stays unusable, also when the file looks as before.
        File.SetLastWriteTimeUtc(_path, Written);
        Assert.Throws<InvalidDataException>(Read);

        void Read() {
            if (original) session.TryReadOriginalMessage(item, out _);
            else session.ReadItem(item);
        }
    }

    [Fact]
    public void ANewFileTimeWithTheSameContentIsAccepted() {
        using CountingFile file = Create("mbox", Written);
        using EmailStore session = EmailStore.Open(file, "mail.mbox");
        EmailStoreItemReference item = session.EnumerateItems().First();

        File.SetLastWriteTimeUtc(_path, Written.AddDays(1));

        Assert.Equal("Message 0", session.ReadItem(item).Document.Subject);
    }

    [Fact]
    public void AFileTimeThatIsNotInThePastDoesNotVouchForTheContent() {
        // A file that is written twice within one step of the file system clock keeps its time.
        DateTime time = DateTime.UtcNow.AddHours(1);
        using CountingFile file = Create("mbox", time);
        using EmailStore session = EmailStore.Open(file, "mail.mbox");
        EmailStoreItemReference item = session.EnumerateItems().First();

        ChangeOneByte();
        File.SetLastWriteTimeUtc(_path, time);

        Assert.Throws<InvalidDataException>(() => session.ReadItem(item));
    }

    [Theory]
    [InlineData("mbox", "mail.mbox")]
    [InlineData("olm", "mail.olm")]
    [InlineData("dbx", "mail.dbx")]
    [InlineData("emlx", "mail.emlx")]
    [InlineData("eml", "cur/1.host")]
    [InlineData("emlx-directory", "Inbox.mbox/Messages/1.emlx")]
    [InlineData("mbox-directory", "archive.mbox/mbox")]
    [InlineData("dbx-catalog", "Inbox.dbx")]
    [InlineData("attachment-file", "Inbox.mbox/Attachments/1/2/part.bin")]
    public void OnlyReadingEverythingFindsAChangeThatKeptTheLengthAndTheTime(string store, string changed) {
        string root = Path.Combine(_path, "store"), file = Path.Combine(root, changed);
        foreach (string operation in new[] { "item", "all", "export" }) {
            Directory.CreateDirectory(Path.GetDirectoryName(file)!);
            File.WriteAllBytes(file, store == "attachment-file" ? new byte[100_000] : Content(store.Split('-')[0]));
            File.SetLastWriteTimeUtc(file, Written);
            if (store == "attachment-file") WriteMessageWithSeparateAttachment(root);
            if (store == "dbx-catalog") File.WriteAllBytes(Path.Combine(root, "Folders.dbx"), DbxStoreReaderTests.CreateFolderCatalog(changed));
            using (CountingFile? source = store.Contains('-') || store == "eml" ? null : new CountingFile(file))
            using (EmailStore session = source != null ? EmailStore.Open(source, changed)
                : EmailStore.Open(store == "dbx-catalog" ? Path.Combine(root, "Folders.dbx") : root)) {
                EmailStoreItemReference item = session.EnumerateItems().First();
                // Files of a directory are known from their first read.
                Assert.NotNull(session.ReadItem(item));

                ChangeOneByte(file);
                File.SetLastWriteTimeUtc(file, Written);

                if (operation == "item") Assert.NotNull(session.ReadItem(item));
                else if (operation == "all") Assert.Throws<InvalidDataException>(() => session.ReadAll());
                else Assert.True(ExportFails(session), "The export did not report the change.");
            }
            Directory.Delete(_path, recursive: true);
        }

        // An export can name a message that failed in its report.
        bool ExportFails(EmailStore session) {
            try { return session.SaveAsMessages(Path.Combine(_path, "export")).HasLoss; }
            catch (InvalidDataException) { return true; }
        }
    }

    [Fact]
    public void ANotesDatabaseIsCheckedByItsLengthAndTimeAfterAnExport() {
        Directory.CreateDirectory(_path);
        string file = Path.Combine(_path, "mail.nsf"), destination = Path.Combine(_path, "export");
        byte[] database = NsfSampleDatabases.CreateAddressBook().ToArray();
        // The end of the database is not used, so every item can still be read.
        File.WriteAllBytes(file, database.Concat(new byte[512]).ToArray());
        File.SetLastWriteTimeUtc(file, Written);
        using var source = new CountingFile(file);
        using EmailStore session = EmailStore.Open(source, "mail.nsf");
        var options = new EmailStoreExportOptions { Format = EmailFileFormat.OutlookMsg, LossPolicy = OfficeLossPolicy.Report };

        ChangeOneByte(file);
        File.SetLastWriteTimeUtc(file, Written);
        Assert.Equal(4, session.ReadAll().Store.Folders.Sum(folder => folder.Items.Count));
        EmailStoreExportReport unnoticed = session.SaveAsMessages(destination, options);
        File.SetLastWriteTimeUtc(file, Written.AddDays(1));
        EmailStoreExportReport noticed = session.SaveAsMessages(destination + "2", options);

        Assert.DoesNotContain(unnoticed.NativeDiagnostics, IsSourceChange);
        Assert.Contains(noticed.NativeDiagnostics, IsSourceChange);
        // What single items lost is in the report next to it.
        Assert.Equal(unnoticed.Entries.Select(Losses), noticed.Entries.Select(Losses));
        Assert.Contains(noticed.Entries, entry => Losses(entry).Contains("EMAIL_STORE_NSF_", StringComparison.Ordinal));

        static bool IsSourceChange(EmailDiagnostic diagnostic) => diagnostic.Code == "EMAIL_STORE_EXPORT_SOURCE_CHANGED";
        static string Losses(EmailStoreExportEntry entry) => string.Join(" ", entry.Diagnostics
            .Where(diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None).Select(diagnostic => diagnostic.Code));
    }

    private void WriteMessageWithSeparateAttachment(string root) {
        string message = "Subject: Message\nMIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=b\n\n--b\nContent-Type: text/plain\n\nBody\n" +
            "--b\nContent-Type: application/octet-stream; name=part.bin\nContent-Disposition: attachment; filename=part.bin\n" +
            "Content-Transfer-Encoding: base64\nX-Apple-Content-Length: 100000\n\n\n--b--\n";
        string path = Path.Combine(root, "Inbox.mbox/Messages/1.partial.emlx");
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, message.Length + "\n" + message);
        File.SetLastWriteTimeUtc(path, Written);
    }

    private void ChangeOneByte() => ChangeOneByte(_path);

    private static void ChangeOneByte(string path) {
        using var output = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite);
        output.Position = output.Length - 20;
        int value = output.ReadByte();
        output.Position = output.Length - 20;
        output.WriteByte((byte)(value ^ 1));
    }

    private CountingFile Create(string format, DateTime written) {
        File.WriteAllBytes(_path, Content(format));
        File.SetLastWriteTimeUtc(_path, written);
        return new CountingFile(_path);
    }

    private static byte[] Content(string format) {
        const int messageCount = 40, size = 32 * 1024;
        string text = new string('x', size) + "\n";
        switch (format) {
            case "mbox":
                return Encoding.ASCII.GetBytes(string.Concat(Enumerable.Range(0, messageCount).Select(index =>
                    "From a@example.com Mon Jan  5 09:30:00 2026\nSubject: Message " + index + "\n\n" + text + "\n")));
            case "eml":
                return Encoding.ASCII.GetBytes("Subject: Message\n\n" + text);
            case "emlx":
                string message = "Subject: Message\n\n" + text;
                return Encoding.ASCII.GetBytes(message.Length + "\n" + message);
            case "dbx":
                byte[] database = DbxStoreReaderTests.CreateDatabase();
                Array.Resize(ref database, messageCount * size);
                return database;
            case "olm":
                var other = new byte[messageCount * size];
                new Random(1).NextBytes(other);
                using (var builder = new OlmTestArchiveBuilder()) {
                    return builder.AddText("Local/Inbox/items.xml",
                        "<emails><email><OPFMessageCopySubject>Message</OPFMessageCopySubject></email></emails>").Add("Local/other", other).Build();
                }
            default: throw new ArgumentOutOfRangeException(nameof(format));
        }
    }

    /// <summary>A file that other code can write while a store reads it, as on systems without mandatory locks.</summary>
    private sealed class CountingFile : FileStream {
        internal CountingFile(string path) : base(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete) { }
        internal long BytesRead { get; set; }

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }
    }
}
