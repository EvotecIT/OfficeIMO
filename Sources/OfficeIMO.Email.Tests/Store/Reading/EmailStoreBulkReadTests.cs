using OfficeIMO.Email.Store.Tests.Olm;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>Operations that read many messages check their source at both ends instead of around every message.</summary>
public sealed class EmailStoreBulkReadTests : IDisposable {
    private const int MessageCount = 40;
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-bulk-read-" + Guid.NewGuid().ToString("N"));

    public EmailStoreBulkReadTests() => Directory.CreateDirectory(_root);

    public void Dispose() => Directory.Delete(_root, recursive: true);

    [Theory]
    [InlineData("mbox")]
    [InlineData("messages")]
    [InlineData("maildir")]
    [InlineData("pst")]
    [InlineData("split")]
    [InlineData("analysis")]
    [InlineData("conversations")]
    [InlineData("reminders")]
    [InlineData("search")]
    [InlineData("validation")]
    public void OperationsDoNotReadAnMboxOncePerMessage(string operation) {
        byte[] mailbox = Mailbox();
        using var stream = new CountingStream(mailbox);
        using EmailStoreSession session = EmailStoreSession.Open(stream, "source.mbox");
        stream.BytesRead = 0;

        Run(session, operation);

        Assert.True(stream.BytesRead < mailbox.Length * 14L,
            $"The operation read {stream.BytesRead} bytes from a {mailbox.Length}-byte mailbox.");
    }

    [Theory]
    [InlineData("messages")]
    [InlineData("pst")]
    public void OperationsDoNotReadAnOlmOncePerMessage(string operation) {
        using var builder = new OlmTestArchiveBuilder();
        byte[] archive = builder.AddText("Local/Inbox/items.xml", "<emails>" + string.Concat(Enumerable.Range(0, MessageCount)
            .Select(index => "<email><OPFMessageCopySubject>Message " + index + "</OPFMessageCopySubject></email>")) + "</emails>").Build();
        using var stream = new CountingStream(archive);
        using EmailStoreSession session = EmailStoreSession.Open(stream, "archive.olm", leaveOpen: true);
        stream.BytesRead = 0;

        Run(session, operation);

        Assert.True(stream.BytesRead < archive.Length * 14L,
            $"The operation read {stream.BytesRead} bytes from a {archive.Length}-byte archive.");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnMboxInAFolderTreeThatChangesDuringAnExportIsNotAccepted(bool toPst) {
        string folder = Path.Combine(_root, "source", "Inbox.mbox");
        Directory.CreateDirectory(folder);
        string file = Path.Combine(folder, "mbox");
        byte[] mailbox = Mailbox();
        File.WriteAllBytes(file, mailbox);
        DateTime written = File.GetLastWriteTimeUtc(file);
        using EmailStoreSession session = EmailStoreSession.Open(Path.Combine(_root, "source"));
        var progress = new FirstReport(() => {
            // Neither the length nor the time of the file gives the change away.
            mailbox[mailbox.Length - 3] = (byte)'y';
            File.WriteAllBytes(file, mailbox);
            File.SetLastWriteTimeUtc(file, written);
        });

        Assert.Throws<InvalidDataException>(() => {
            if (toPst) session.SaveAsPst(Path.Combine(_root, "out.pst"), new EmailStorePstConversionOptions { Progress = progress });
            else session.SaveAsMessages(Path.Combine(_root, "out"), new EmailStoreExportOptions { Progress = progress });
        });
        Assert.False(File.Exists(Path.Combine(_root, "out.pst")));
    }

    private void Run(EmailStoreSession session, string operation) {
        string destination = Path.Combine(_root, "out");
        switch (operation) {
            case "mbox": Assert.Equal(MessageCount, session.SaveAsMbox(destination + ".mbox").SucceededCount); break;
            case "messages": Assert.Equal(MessageCount, session.SaveAsMessages(destination).SucceededCount); break;
            case "maildir":
                Assert.Equal(MessageCount, session.SaveAsMailDirectory(destination,
                    new EmailStoreNativeDirectoryExportOptions { Format = EmailStoreNativeDirectoryFormat.Maildir }).SucceededCount);
                break;
            case "pst": Assert.Equal(MessageCount, session.SaveAsPst(destination + ".pst",
                new EmailStorePstConversionOptions { LossPolicy = OfficeLossPolicy.Report }).ConvertedItems); break;
            case "split": Assert.Single(session.SplitToPst(destination + ".pst").Parts); break;
            case "analysis": Assert.Equal(MessageCount, session.AnalyzeArchive().ItemsProjected); break;
            case "conversations": Assert.Equal(MessageCount, session.BuildConversationGraph().Nodes.Count); break;
            case "reminders": Assert.True(session.GetReminders().IsComplete); break;
            case "search": Assert.Equal(MessageCount, session.SearchContent(new EmailStoreContentQuery(new[] { "body" })).Results.Count); break;
            case "validation":
                Assert.Equal(MessageCount, session.Validate(
                    new EmailStoreValidationOptions { Mode = EmailStoreValidationMode.FullItems }).ItemsExamined);
                break;
            default: throw new ArgumentOutOfRangeException(nameof(operation));
        }
    }

    private static byte[] Mailbox() => Encoding.ASCII.GetBytes(string.Concat(Enumerable.Range(0, MessageCount).Select(index =>
        "From a@example.com Mon Jan  5 09:30:00 2026\nFrom: a@example.com\nMessage-ID: <" + index +
        "@example.com>\nSubject: Message " + index + "\n\nbody " + new string('x', 400) + "\n\n")));

    private sealed class FirstReport : IProgress<OfficeProgress> {
        private Action? _action;
        internal FirstReport(Action action) => _action = action;

        public void Report(OfficeProgress value) {
            Action? action = _action;
            _action = null;
            action?.Invoke();
        }
    }

    private sealed class CountingStream : MemoryStream {
        internal CountingStream(byte[] bytes) : base(bytes, writable: false) { }
        internal long BytesRead { get; set; }

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }

        public override int ReadByte() {
            int value = base.ReadByte();
            if (value >= 0) BytesRead++;
            return value;
        }
    }
}
