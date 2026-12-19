using OfficeIMO.Email;
using System.Globalization;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstWriterOutputLimitTests {
    [Fact]
    public void ItemOverTheOutputLimitIsRefusedWholeSoTheExportContinuesInANewPst() {
        const int itemCount = 40;
        const long limit = 1_536L * 1024;
        string root = Path.Combine(Path.GetTempPath(), "officeimo-pst-split-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            var parts = new List<string>();
            int next = 0;
            while (next < itemCount) {
                Assert.True(parts.Count < 10, "The export did not make progress.");
                string path = Path.Combine(root, "part" + (parts.Count + 1) + ".pst");
                string checkpoint = Path.Combine(root, "part" + (parts.Count + 1) + ".checkpoint");
                var options = new EmailStorePstWriterOptions { MaxOutputBytes = limit, CheckpointPath = checkpoint };
                EmailStorePstWriter writer = EmailStorePstWriter.Create(path, options);
                try {
                    EmailStoreFolderId folder = writer.AddFolder("Inbox", containerClass: "IPF.Note");
                    long projected = writer.ProjectedLength;
                    while (next < itemCount) {
                        try {
                            writer.AddItem(folder, CreateMessage(next));
                        } catch (OfficeLimitExceededException exception) {
                            Assert.Equal(nameof(EmailStorePstWriterOptions.MaxOutputBytes), exception.LimitName);
                            Assert.Equal(projected, writer.ProjectedLength);
                            break;
                        }
                        next++;
                        Assert.True(writer.ProjectedLength >= projected);
                        projected = writer.ProjectedLength;
                        if (next == 3) {
                            // A resumed writer keeps counting toward the same limit.
                            writer.Checkpoint();
                            writer.Dispose();
                            writer = EmailStorePstWriter.Resume(checkpoint);
                            Assert.Equal(projected, writer.ProjectedLength);
                        }
                    }

                    EmailStorePstWriteReport report = writer.Complete();
                    Assert.True(report.BytesWritten <= projected, $"{report.BytesWritten:N0} > projected {projected:N0}.");
                    Assert.True(new FileInfo(path).Length <= limit);
                    parts.Add(path);
                } finally {
                    writer.Dispose();
                }
            }

            Assert.True(parts.Count >= 2);
            var subjects = new List<string>();
            foreach (string part in parts) {
                using EmailStoreSession session = EmailStoreSession.Open(part);
                foreach (EmailStoreItemReference reference in session.EnumerateItems()) {
                    EmailStoreItem item = session.ReadItem(reference);
                    Assert.Equal(48 * 1024, Assert.Single(item.Document.Attachments).Length);
                    subjects.Add(item.Document.Subject!);
                }
            }
            Assert.Equal(Enumerable.Range(0, itemCount).Select(Subject), subjects);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ItemAndFolderCountLimitsThrowTheLimitExceptionAndLeaveTheWriterUsable() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pst-count-limit-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { MaxFolders = 1, MaxItems = 2 })) {
                EmailStoreFolderId folder = writer.AddFolder("Inbox");
                OfficeLimitExceededException folderLimit = Assert.Throws<OfficeLimitExceededException>(
                    () => writer.AddFolder("Archive").Value);
                Assert.Equal(nameof(EmailStorePstWriterOptions.MaxFolders), folderLimit.LimitName);

                writer.AddItem(folder, EmailDocument.Create().Subject("First"));
                writer.AddItem(folder, EmailDocument.Create().Subject("Second"));
                OfficeLimitExceededException itemLimit = Assert.Throws<OfficeLimitExceededException>(
                    () => writer.AddItem(folder, EmailDocument.Create().Subject("Third")).Value);
                Assert.Equal(nameof(EmailStorePstWriterOptions.MaxItems), itemLimit.LimitName);

                writer.Complete();
            }

            using EmailStoreSession session = EmailStoreSession.Open(path);
            Assert.DoesNotContain(session.Folders, folder => folder.Name == "Archive");
            Assert.Equal(new[] { "First", "Second" },
                session.EnumerateItems().Select(reference => session.ReadItem(reference).Document.Subject));
        } finally {
            File.Delete(path);
        }
    }

    private static string Subject(int index) => "Message " + index.ToString("D2", CultureInfo.InvariantCulture);

    private static EmailDocument CreateMessage(int index) {
        var content = new byte[48 * 1024];
        new Random(index).NextBytes(content);
        EmailDocument document = EmailDocument.Create().Subject(Subject(index)).MessageClass("IPM.Note")
            .From(new EmailAddress("sender@example.test", "Sender"));
        document.Body.Text = "Body of " + Subject(index);
        document.AddAttachment(new EmailAttachment {
            FileName = "payload.bin",
            ContentType = "application/octet-stream",
            Content = content,
            Length = content.Length
        });
        return document;
    }
}
