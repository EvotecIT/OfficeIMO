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

            Assert.Equal(2, Export(session, target, Path.Combine(root, "all"), long.MaxValue, progress).Succeeded);
            OfficeProgress completed = Assert.Single(progress.Reports, report => report.Stage == OfficeProgressStage.Completed);
            Assert.Equal(2, completed.CompletedCount);
            long total = Assert.NotNull(completed.CompletedBytes);

            (int succeeded, bool hasLoss) = Export(session, target, Path.Combine(root, "limited"), total - 1, progress: null);

            Assert.Equal(1, succeeded);
            Assert.True(hasLoss);
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void PstOverTheOutputLimitLeavesTheDestinationUntouched() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pst-limit-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            File.WriteAllText(path, "existing");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path, new EmailStorePstWriterOptions { MaxOutputBytes = 4_096 })) {
                Assert.Throws<EmailLimitExceededException>(() => {
                    writer.AddItem(writer.AddFolder("Inbox"), new EmailDocument { Subject = "Too large" });
                    writer.Complete();
                });
            }

            Assert.Equal("existing", File.ReadAllText(path));
        } finally {
            File.Delete(path);
        }
    }

    private static (int Succeeded, bool HasLoss) Export(EmailStoreSession session, string target, string destination,
        long maxOutputBytes, IProgress<OfficeProgress>? progress) {
        if (target == "mbox") {
            EmailStoreMboxExportReport mbox = session.ExportToMbox(destination + ".mbox", new EmailStoreMboxExportOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = maxOutputBytes,
                Progress = progress
            });
            return (mbox.SucceededCount, mbox.HasLoss);
        }
        EmailStoreExportReport report = target == "maildir"
            ? session.ExportToNativeDirectory(destination, new EmailStoreNativeDirectoryExportOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = maxOutputBytes,
                Progress = progress
            })
            : session.ExportToDirectory(destination, new EmailStoreExportOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxOutputBytes = maxOutputBytes,
                Progress = progress
            });
        return (report.SucceededCount, report.HasLoss);
    }

    private static byte[] CreateMailbox() {
        var mailbox = new EmailMailbox();
        foreach (string subject in new[] { "First", "Second" }) {
            mailbox.Messages.Add(new EmailMailboxEntry(new EmailDocument { Subject = subject, Body = { Text = subject + " body" } }));
        }
        return mailbox.ToBytes();
    }

    private sealed class RecordedProgress : IProgress<OfficeProgress> {
        internal List<OfficeProgress> Reports { get; } = new();
        public void Report(OfficeProgress value) => Reports.Add(value);
    }
}
