using OfficeIMO.Email.Store.Tests.Olm;
using OfficeIMO.Email.Tests;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>Reading one item from a file notices a changed file without reading the complete file again.</summary>
public sealed class EmailStoreSourceCheckTests : IDisposable {
    private static readonly DateTime Written = new DateTime(2026, 1, 5, 9, 30, 0, DateTimeKind.Utc);
    private readonly string _path = Path.Combine(Path.GetTempPath(), "officeimo-source-check-" + Guid.NewGuid().ToString("N"));

    public void Dispose() => File.Delete(_path);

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
    [InlineData("mbox")]
    [InlineData("olm")]
    [InlineData("dbx")]
    [InlineData("emlx")]
    public void ReadingEverythingComparesTheContentOfAFileThatKeptItsTime(string format) {
        using CountingFile file = Create(format, Written);
        using EmailStore session = EmailStore.Open(file, "mail." + format);

        ChangeOneByte();
        File.SetLastWriteTimeUtc(_path, Written);

        Assert.Throws<InvalidDataException>(() => session.ReadAll());
    }

    private void ChangeOneByte() {
        using var output = new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite);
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
