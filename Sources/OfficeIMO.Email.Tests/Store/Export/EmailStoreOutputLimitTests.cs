using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreOutputLimitTests {
    [Theory]
    [InlineData("eml")]
    [InlineData("maildir")]
    [InlineData("mbox")]
    public void OutputLimitCoversTheWholeExportAndProgressReportsItsSize(string target) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-export-limit-" + Guid.NewGuid().ToString("N"));
        try {
            using var source = new MemoryStream(CreateMailbox());
            using EmailStoreSession session = EmailStoreSession.Open(source, "source.mbox");
            var progress = new RecordedProgress();

            Assert.Equal(2, Export(session, target, Path.Combine(root, "all"), long.MaxValue, progress));
            OfficeProgress completed = Assert.Single(progress.Reports, report => report.Stage == OfficeProgressStage.Completed);
            Assert.Equal(2, completed.CompletedCount);
            long total = Assert.NotNull(completed.CompletedBytes);

            string limited = Path.Combine(root, "limited");
            var exceeded = Assert.Throws<OfficeLimitExceededException>(() => Export(session, target, limited, total - 1, progress: null));

            Assert.Equal(nameof(OfficeOutputOptions.MaxOutputBytes), exceeded.LimitName);
            // One mailbox file is published whole or not at all. A directory keeps the messages that fitted.
            int messages = target == "mbox" ? 0 : CountMessages(limited);
            Assert.Equal(target == "mbox" ? 0 : 1, messages);
            Assert.False(File.Exists(limited + ".mbox"));
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MessageThatCannotBeWrittenDoesNotUseTheOutputLimit() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-export-limit-" + Guid.NewGuid().ToString("N"));
        string? blocked = null;
        try {
            using var source = new MemoryStream(CreateMailbox());
            using EmailStoreSession session = EmailStoreSession.Open(source, "source.mbox");
            EmailStoreExportReport all = session.SaveAsMessages(root, new EmailStoreExportOptions { LossPolicy = OfficeLossPolicy.Report });
            blocked = all.Entries[0].DestinationPath!;
            File.SetAttributes(blocked, FileAttributes.ReadOnly);

            EmailStoreExportReport limited = session.SaveAsMessages(root, new EmailStoreExportOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = all.Entries.Sum(entry => entry.BytesWritten) - 1
            });

            Assert.Equal(new[] { false, true }, limited.Entries.Select(entry => entry.Succeeded));
        } finally {
            if (blocked != null) File.SetAttributes(blocked, FileAttributes.Normal);
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void PstOverTheOutputLimitLeavesTheDestinationUntouched() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pst-limit-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            File.WriteAllText(path, "existing");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path, new EmailStorePstWriterOptions { MaxOutputBytes = 4_096 })) {
                Assert.Throws<OfficeLimitExceededException>(() => {
                    writer.AddItem(writer.AddFolder("Inbox"), EmailDocument.Create().Subject("Too large"));
                    writer.Complete();
                });
            }

            Assert.Equal("existing", File.ReadAllText(path));
        } finally {
            File.Delete(path);
        }
    }

    private static int CountMessages(string directory) =>
        Directory.GetFiles(directory, "*", SearchOption.AllDirectories).Count(path => !path.EndsWith(".tsv", StringComparison.Ordinal));

    private static int Export(EmailStoreSession session, string target, string destination,
        long maxOutputBytes, IProgress<OfficeProgress>? progress) {
        if (target == "mbox") {
            EmailStoreMboxExportReport mbox = session.SaveAsMbox(destination + ".mbox", new EmailStoreMboxExportOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = maxOutputBytes,
                Progress = progress
            });
            return mbox.SucceededCount;
        }
        EmailStoreExportReport report = target == "maildir"
            ? session.SaveAsMailDirectory(destination, new EmailStoreNativeDirectoryExportOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = maxOutputBytes,
                Progress = progress
            })
            : session.SaveAsMessages(destination, new EmailStoreExportOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = maxOutputBytes,
                Progress = progress
            });
        return report.SucceededCount;
    }

    private static byte[] CreateMailbox() {
        var mailbox = EmailMailbox.Create();
        foreach (string subject in new[] { "First", "Second" }) {
            mailbox.AddMessage(new EmailMailboxEntry(EmailDocument.Create().Subject(subject).Body(mailBody => { mailBody.Text = subject + " body"; })));
        }
        return mailbox.ToBytes();
    }

    private sealed class RecordedProgress : IProgress<OfficeProgress> {
        internal List<OfficeProgress> Reports { get; } = new();
        public void Report(OfficeProgress value) => Reports.Add(value);
    }
}
