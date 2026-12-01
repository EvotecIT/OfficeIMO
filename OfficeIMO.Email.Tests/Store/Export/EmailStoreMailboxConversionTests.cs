using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreMailboxConversionTests {
    private static readonly DateTimeOffset FirstDate = new DateTimeOffset(2026, 1, 5, 9, 30, 0, TimeSpan.Zero);
    private static readonly DateTimeOffset SecondDate = new DateTimeOffset(2026, 2, 7, 14, 0, 0, TimeSpan.FromHours(1));

    [Theory]
    [InlineData(EmailStoreMailboxFormat.Mbox)]
    [InlineData(EmailStoreMailboxFormat.Maildir)]
    public void PstConvertsWithFolderTreeFlagsAndDates(EmailStoreMailboxFormat format) {
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                string inbox = writer.AddFolder("Inbox");
                string projects = writer.AddFolder("Projects", inbox);
                writer.AddFolder("Empty");
                writer.AddItem(inbox, Message("Read and flagged", FirstDate, read: true, flagged: true));
                writer.AddItem(projects, Message("Unread child", SecondDate, read: false, flagged: false));
                writer.Complete();
            }
            string destination = Path.Combine(root, "converted");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(pst, destination, format);

            AssertCommitted(report);
            Assert.Equal(EmailStoreFormat.Pst, report.SourceFormat);
            Assert.Equal(2, report.SucceededCount);
            Assert.Contains(report.Folders, folder => folder.Name == "Empty" && folder.SucceededCount == 0);
            Assert.All(report.Folders, folder => Assert.StartsWith(destination, folder.DestinationPath, StringComparison.Ordinal));
            Assert.DoesNotContain(Directory.EnumerateDirectories(root), path =>
                Path.GetFileName(path).Contains(".officeimo-staging-", StringComparison.Ordinal));

            using EmailStoreSession reopened = EmailStoreSession.Open(destination);
            Dictionary<string, EmailDocument> documents = ReadAll(reopened);
            EmailDocument first = documents["Read and flagged"];
            EmailDocument second = documents["Unread child"];
            Assert.Equal(FirstDate, first.Date);
            Assert.Equal(SecondDate, second.Date);
            Assert.True(first.MessageMetadata.IsRead);
            Assert.True(first.Properties["Emlx:Flag:Flagged"] is true);
            Assert.False(second.MessageMetadata.IsRead == true);

            string childFolder = FolderPath(reopened, reopened.EnumerateItems()
                .Single(reference => reopened.ReadSummary(reference).Subject == "Unread child").FolderId);
            string parentFolder = FolderPath(reopened, reopened.EnumerateItems()
                .Single(reference => reopened.ReadSummary(reference).Subject == "Read and flagged").FolderId);
            Assert.StartsWith(parentFolder + "/", childFolder, StringComparison.Ordinal);
            Assert.Contains("Projects", childFolder, StringComparison.Ordinal);
            EmailStoreMailboxConversionFolder empty = Assert.Single(report.Folders, folder => folder.Name == "Empty");
            if (format == EmailStoreMailboxFormat.Mbox) {
                Assert.Equal("mbox", Path.GetFileName(empty.DestinationPath));
                Assert.Equal("Empty.mbox", Path.GetFileName(Path.GetDirectoryName(empty.DestinationPath)));
                Assert.Equal(0, new FileInfo(empty.DestinationPath).Length);
            } else {
                Assert.True(Directory.Exists(Path.Combine(empty.DestinationPath, "cur")));
            }
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MboxAndMaildirRoundTripKeepsFlags() {
        string root = CreateRoot();
        try {
            string mbox = Path.Combine(root, "source.mbox");
            File.WriteAllText(mbox,
                "From a@example.com Mon Jan  5 09:30:00 2026\n" +
                "Subject: Answered\nDate: Mon, 05 Jan 2026 09:30:00 +0000\nStatus: RO\nX-Status: AF\n\nBody one\n\n" +
                "From b@example.com Tue Jan  6 10:00:00 2026\n" +
                "Subject: Deleted\nDate: Tue, 06 Jan 2026 10:00:00 +0000\nStatus: O\nX-Status: D\n\nBody two\n",
                new UTF8Encoding(false));
            string maildir = Path.Combine(root, "maildir");
            string back = Path.Combine(root, "back");

            AssertCommitted(EmailStoreConverter.ConvertMailbox(mbox, maildir, EmailStoreMailboxFormat.Maildir));
            if (Array.IndexOf(Path.GetInvalidFileNameChars(), ':') < 0) {
                string[] names = Directory.EnumerateFiles(maildir, "*", SearchOption.AllDirectories)
                    .Select(Path.GetFileName).Where(name => name!.Contains(":2,", StringComparison.Ordinal)).ToArray()!;
                Assert.Contains(names, name => name.EndsWith(":2,FRS", StringComparison.Ordinal));
                Assert.Contains(names, name => name.EndsWith(":2,T", StringComparison.Ordinal));
            }
            AssertCommitted(EmailStoreConverter.ConvertMailbox(maildir, back, EmailStoreMailboxFormat.Mbox));

            using EmailStoreSession reopened = EmailStoreSession.Open(back);
            Dictionary<string, EmailDocument> documents = ReadAll(reopened);
            Assert.Equal(2, documents.Count);
            if (Array.IndexOf(Path.GetInvalidFileNameChars(), ':') < 0) {
                EmailDocument answered = documents["Answered"];
                Assert.True(answered.MessageMetadata.IsRead);
                Assert.True(answered.Properties["Emlx:Flag:Answered"] is true);
                Assert.True(answered.Properties["Emlx:Flag:Flagged"] is true);
                EmailDocument deleted = documents["Deleted"];
                Assert.False(deleted.MessageMetadata.IsRead == true);
                Assert.True(deleted.Properties["Emlx:Flag:Deleted"] is true);
            }
            Assert.Equal(new DateTimeOffset(2026, 1, 6, 10, 0, 0, TimeSpan.Zero), documents["Deleted"].Date);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void RefusesNonEmptyDestinationWithoutTouchingIt() {
        string root = CreateRoot();
        try {
            string mbox = WriteTwoMessageMbox(root);
            string destination = Path.Combine(root, "existing");
            Directory.CreateDirectory(destination);
            File.WriteAllText(Path.Combine(destination, "keep.txt"), "keep");

            EmailStoreMailboxConversionReport report =
                EmailStoreConverter.ConvertMailbox(mbox, destination, EmailStoreMailboxFormat.Mbox);

            Assert.False(report.Committed);
            Assert.True(report.HasErrors);
            Assert.Contains(report.NativeDiagnostics, diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MAILBOX_CONVERSION_DESTINATION_EXISTS");
            Assert.Equal(new[] { "keep.txt" }, Directory.GetFileSystemEntries(destination).Select(Path.GetFileName));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(EmailConversionLossPolicy.Block, false)]
    [InlineData(EmailConversionLossPolicy.Warn, true)]
    public void LossPolicyDecidesWhetherTruncatedOutputIsCommitted(EmailConversionLossPolicy policy, bool committed) {
        string root = CreateRoot();
        try {
            string mbox = WriteTwoMessageMbox(root);
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(mbox, destination,
                EmailStoreMailboxFormat.Maildir, options: new EmailStoreMailboxConversionOptions(policy, maxItems: 1));

            Assert.True(report.WasTruncated);
            Assert.True(report.HasLoss);
            Assert.Equal(committed, report.Committed);
            Assert.Equal(committed, Directory.Exists(destination));
            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_CONVERSION_TRUNCATED");
            if (!committed) {
                Assert.Contains(report.NativeDiagnostics, diagnostic =>
                    diagnostic.Code == "EMAIL_STORE_MAILBOX_CONVERSION_LOSS_BLOCKED");
            }
            Assert.Equal((committed ? new[] { "out" } : Array.Empty<string>()).Concat(new[] { "source.mbox" }),
                Directory.GetFileSystemEntries(root).Select(Path.GetFileName).OrderBy(name => name, StringComparer.Ordinal));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void RefusesDestinationInsideMailboxDirectorySource() {
        string root = CreateRoot();
        try {
            string mbox = WriteTwoMessageMbox(root);
            string maildir = Path.Combine(root, "maildir");
            AssertCommitted(EmailStoreConverter.ConvertMailbox(mbox, maildir, EmailStoreMailboxFormat.Maildir));

            Assert.Throws<InvalidOperationException>(() => EmailStoreConverter.ConvertMailbox(
                maildir, Path.Combine(maildir, "nested"), EmailStoreMailboxFormat.Mbox));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(EmailConversionLossPolicy.Warn)]
    [InlineData(EmailConversionLossPolicy.Block)]
    public void MaildirFlagsBecomeMboxHeadersAndInvalidatedSignaturesFollowLossPolicy(EmailConversionLossPolicy policy) {
        if (Array.IndexOf(Path.GetInvalidFileNameChars(), ':') >= 0) return;
        string root = CreateRoot();
        try {
            string maildir = Path.Combine(root, "maildir");
            foreach (string part in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(maildir, part));
            File.WriteAllText(Path.Combine(maildir, "cur", "1700000000.1.host:2,FS"),
                "Subject: Flagged\r\nDate: Mon, 05 Jan 2026 09:30:00 +0000\r\n\r\nBody\r\n", new UTF8Encoding(false));
            File.WriteAllText(Path.Combine(maildir, "cur", "1700000001.2.host:2,S"),
                "DKIM-Signature: v=1; a=rsa-sha256; d=example.com; s=s1; bh=AAAA; b=BBBB\r\n" +
                "Subject: Signed\r\nDate: Mon, 05 Jan 2026 10:30:00 +0000\r\n\r\nBody\r\n", new UTF8Encoding(false));
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(maildir, destination,
                EmailStoreMailboxFormat.Mbox, options: new EmailStoreMailboxConversionOptions(policy));

            if (policy == EmailConversionLossPolicy.Block) {
                Assert.False(report.Committed);
                Assert.Equal(1, report.FailedCount);
                Assert.False(Directory.Exists(destination));
                return;
            }
            Assert.True(report.Committed);
            Assert.Equal(2, report.SucceededCount);
            Assert.True(report.HasLoss);
            Assert.Contains(report.Folders.SelectMany(folder => folder.Diagnostics),
                diagnostic => diagnostic.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED");
            string mbox = File.ReadAllText(Assert.Single(report.Folders, folder => folder.SucceededCount == 2).DestinationPath);
            Assert.Contains("X-Status: F", mbox, StringComparison.Ordinal);
            Assert.Equal(2, CountOccurrences(mbox, "Status: RO"));
            Assert.DoesNotContain("DKIM-Signature", mbox, StringComparison.OrdinalIgnoreCase);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private static int CountOccurrences(string text, string value) {
        int count = 0;
        for (int index = text.IndexOf(value, StringComparison.Ordinal); index >= 0;
             index = text.IndexOf(value, index + value.Length, StringComparison.Ordinal)) {
            if (index == 0 || text[index - 1] == '\n') count++;
        }
        return count;
    }

    private static void AssertCommitted(EmailStoreMailboxConversionReport report) {
        Assert.True(report.Committed, string.Join(Environment.NewLine, report.NativeDiagnostics
            .Concat(report.Folders.SelectMany(folder => folder.Diagnostics))
            .Select(diagnostic => diagnostic.Code + ": " + diagnostic.Message)));
        Assert.False(report.WasTruncated);
        Assert.Equal(0, report.FailedCount);
    }

    private static Dictionary<string, EmailDocument> ReadAll(EmailStoreSession session) =>
        session.EnumerateItems().Select(reference => session.ReadItem(reference).Document)
            .ToDictionary(document => document.Subject ?? string.Empty, StringComparer.Ordinal);

    private static string FolderPath(EmailStoreSession session, string folderId) {
        var byId = session.Folders.ToDictionary(folder => folder.Id, StringComparer.Ordinal);
        var parts = new List<string>();
        for (string? current = folderId; current != null && byId.TryGetValue(current, out EmailStoreFolderInfo? folder);
             current = folder.ParentId) {
            parts.Insert(0, folder.Name);
        }
        return string.Join("/", parts);
    }

    private static EmailDocument Message(string subject, DateTimeOffset date, bool read, bool flagged) {
        var document = new EmailDocument {
            Subject = subject,
            Date = date,
            From = new EmailAddress("sender@example.com", "Sender")
        };
        document.Body.Text = subject + " body";
        document.MessageMetadata.IsRead = read;
        if (flagged) document.MessageMetadata.FollowUp.Status = OutlookFollowUpStatus.Flagged;
        return document;
    }

    private static string WriteTwoMessageMbox(string root) {
        string path = Path.Combine(root, "source.mbox");
        File.WriteAllText(path,
            "From a@example.com Mon Jan  5 09:30:00 2026\nSubject: One\n\nBody one\n\n" +
            "From b@example.com Tue Jan  6 10:00:00 2026\nSubject: Two\n\nBody two\n",
            new UTF8Encoding(false));
        return path;
    }

    private static string CreateRoot() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-mailbox-convert-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        return root;
    }
}
