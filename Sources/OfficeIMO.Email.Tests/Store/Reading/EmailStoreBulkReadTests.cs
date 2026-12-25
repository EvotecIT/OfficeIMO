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
    [InlineData("pst")]
    [InlineData("convert")]
    [InlineData("messages")]
    [InlineData("maildir")]
    public void AnMboxInAFolderTreeThatChangesDuringAnExportIsNotAccepted(string operation) {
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

        string destination = Path.Combine(_root, "out");
        if (operation is "pst" or "convert") {
            Assert.Throws<InvalidDataException>(() => {
                if (operation == "pst") session.SaveAsPst(destination, new EmailStorePstConversionOptions { Progress = progress });
                else session.ConvertMailbox(destination, EmailStoreMailboxFormat.Maildir, new EmailStoreMailboxConversionOptions { Progress = progress });
            });
            Assert.False(File.Exists(destination) || Directory.Exists(destination));
            return;
        }
        // These write one file per message as they go, so the report has to say which files exist and that they are suspect.
        EmailStoreExportReport report = operation == "messages"
            ? session.SaveAsMessages(destination, new EmailStoreExportOptions { Progress = progress })
            : session.SaveAsMailDirectory(destination, new EmailStoreNativeDirectoryExportOptions {
                Format = EmailStoreNativeDirectoryFormat.Maildir, Progress = progress
            });
        Assert.True(report.HasErrors);
        Assert.True(report.HasLoss);
        Assert.Contains(report.NativeDiagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_SOURCE_CHANGED");
        Assert.All(report.Entries.Where(entry => entry.Succeeded), entry => Assert.True(File.Exists(entry.DestinationPath)));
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void APstThatGrowsDuringAnExportToFilesIsReported(bool recovery) {
        using var source = new MemoryStream();
        byte[] pst = PstWithOrphan();
        source.Write(pst, 0, pst.Length);
        source.Position = 0;
        using EmailStoreSession session = EmailStoreSession.Open(source, "source.pst");
        string destination = Path.Combine(_root, "out");
        var progress = new FirstReport(() => source.SetLength(source.Length + 512));

        IReadOnlyList<EmailStoreDiagnostic> diagnostics = recovery
            ? session.SaveRecoverableItemsAsDirectory(destination,
                new EmailStoreRecoveryExportOptions { LossPolicy = OfficeLossPolicy.Report, Progress = progress }).NativeDiagnostics
            : session.SaveAsMessages(destination,
                new EmailStoreExportOptions { LossPolicy = OfficeLossPolicy.Report, Progress = progress }).NativeDiagnostics;

        Assert.Single(diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_SOURCE_CHANGED");
    }

    /// <summary>A PST with one listed message, and one that is only in the node index.</summary>
    private byte[] PstWithOrphan() {
        string path = Path.Combine(_root, "source.pst");
        uint orphan, otherFolder;
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
            EmailStoreFolderId folder = writer.AddFolder("Folder");
            otherFolder = Node(writer.AddFolder("Other").Value);
            writer.AddItem(folder, EmailDocument.Create().Subject("Listed"));
            orphan = Node(writer.AddItem(folder, EmailDocument.Create().Subject("Orphan")).Value);
            writer.Complete();
        }
        byte[] pst = File.ReadAllBytes(path);
        Assert.True(PstMigrationCompletionTests.EditNbtLeafEntry(pst, checked((int)PstBinary.UInt64(pst, 224)), orphan, otherFolder));
        return pst;

        static uint Node(string id) => uint.Parse(id.Substring(4), System.Globalization.NumberStyles.HexNumber,
            System.Globalization.CultureInfo.InvariantCulture);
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
}
