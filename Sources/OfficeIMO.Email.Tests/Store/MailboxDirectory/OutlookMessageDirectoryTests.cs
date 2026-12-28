using OfficeIMO.Core.Internal;
using OfficeIMO.Email.Tests;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>A folder of MSG and OFT files is a mailbox like a folder of EML files.</summary>
public sealed class OutlookMessageDirectoryTests {
    private static readonly DateTimeOffset Sent = new DateTimeOffset(2026, 3, 2, 10, 0, 0, TimeSpan.Zero);

    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.OutlookTemplate)]
    public void AnExportOfAPstToOutlookFilesOpensAsTheSameMailbox(EmailFileFormat format) => WithFolder(root => {
        string pst = Path.Combine(root, "source.pst"), messages = Path.Combine(root, "messages");
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
            EmailStoreFolderId inbox = writer.AddFolder("Inbox", specialFolderKind: EmailStoreSpecialFolderKind.Inbox);
            EmailDocument read = Message("Read and flagged");
            read.MessageMetadata.IsRead = true;
            read.MessageMetadata.FollowUp.Status = OutlookFollowUpStatus.Flagged;
            read.MessageMetadata.Categories.Add("Suppliers");
            read.ReceivedDate = Sent.AddMinutes(5);
            writer.AddItem(inbox, read);
            writer.AddItem(writer.AddFolder("Plans: 2026/27", inbox), Message("Unread"));
            EmailStoreFolderId people = writer.AddFolder("People", containerClass: "IPF.Contact");
            foreach (string name in new[] { "contact", "appointment", "task" }) writer.AddItem(people, EmailDocument.Load(Native(name)));
            writer.Complete();
        }
        using EmailStore source = EmailStore.Open(pst);
        Assert.Equal(5, source.SaveAsMessages(messages, new EmailStoreExportOptions { Format = format }).ItemsWritten);

        using EmailStore reopened = EmailStore.Open(messages);

        Assert.Equal(EmailStoreFormat.MailboxDirectory, reopened.Format);
        Assert.Empty(reopened.Diagnostics);
        string[] expected = Describe(source);
        Assert.Equal(5, expected.Length);
        Assert.Equal(expected, Describe(reopened));
        Assert.All(reopened.EnumerateItems(), item => {
            Assert.False(reopened.TryReadOriginalMessage(item, out _));
            Assert.Equal(format, reopened.ReadItem(item).Document.Format);
        });
    });

    [Fact]
    public void ADamagedFileIsReportedForItsItemAndTheOthersAreRead() => WithFolder(root => {
        string mail = Path.Combine(root, "mail");
        Directory.CreateDirectory(mail);
        foreach (string name in new[] { "plain", "contact", "nested" }) File.Copy(Native(name), Path.Combine(mail, name + ".msg"));
        byte[] whole = File.ReadAllBytes(Native("html"));
        File.WriteAllBytes(Path.Combine(mail, "cut.msg"), whole.Take(whole.Length / 3).ToArray());
        File.WriteAllBytes(Path.Combine(mail, "zeros.MSG"), new byte[4096]);
        File.WriteAllBytes(Path.Combine(mail, "short.msg"), OfficeCompoundFileWriter.Write(new[] { new OfficeCompoundStream("__properties_version1.0", new byte[1]) }));
        const string text = "From: ada@example.com\r\nSubject: Internet message\r\n\r\nBody\r\n";
        File.WriteAllText(Path.Combine(mail, "a.eml"), text);
        File.WriteAllText(Path.Combine(mail, "b.emlx"), text.Length + "\n" + text);
        using EmailStore store = EmailStore.Open(mail);

        EmailStoreSearchReport found = store.Search(new EmailStoreQuery());
        Assert.Equal(new[] { "a.eml", "b.emlx", "contact.msg", "nested.msg", "plain.msg" }, found.Results.Select(result => FileName(result.Reference)));
        Assert.Equal(3, found.ItemsSkipped);
        Assert.Equal(new[] { "a.eml", "b.emlx" }, store.EnumerateItems().Where(item => store.TryReadOriginalMessage(item, out _)).Select(FileName));

        EmailStoreExportReport[] exports = {
            store.SaveAsMessages(Path.Combine(root, "eml")),
            store.SaveAsMbox(Path.Combine(root, "mail.mbox")),
            store.SaveAsMailDirectory(Path.Combine(root, "maildir"), new EmailStoreMailDirectoryExportOptions())
        };
        Assert.All(exports, export => Assert.Equal(new[] { "cut.msg", "short.msg", "zeros.MSG" },
            export.Entries.Where(entry => !entry.Succeeded).Select(entry => FileName(entry.Reference))));
        EmailStoreFolderExportReport zimbra = store.SaveAsZimbraArchive(Path.Combine(root, "mail.tgz"));
        Assert.Equal((5, 3), (zimbra.ItemsWritten, zimbra.ItemsFailed));
        string pst = Path.Combine(root, "mail.pst");
        EmailStorePstExportReport converted = store.SaveAsPst(pst);
        Assert.Equal((5L, 3L), ((long)converted.ItemsWritten, (long)converted.ItemsSkipped));
        using EmailStore reopened = EmailStore.Open(pst);
        Assert.Single(reopened.EnumerateItems(), item => reopened.ReadSummary(item).OutlookItemKind == OutlookItemKind.Contact);
    });

    /// <summary>The names in a Maildir say nothing, so the content decides there, and an EML name does not make an MSG file an internet message.</summary>
    [Fact]
    public void TheContentDecidesWhetherAFileHasAnOriginalMessage() => WithFolder(root => {
        foreach (string directory in new[] { "cur", "new" }) Directory.CreateDirectory(Path.Combine(root, directory));
        foreach (string file in new[] { Path.Combine("cur", "1.host"), Path.Combine("cur", "3.oft"), "renamed.eml", "renamed.emlx" }) {
            Message("Draft").Save(Path.Combine(root, file), new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg });
        }
        foreach (string text in new[] { Path.Combine("cur", "2.msg"), "saved.msg" }) File.WriteAllText(Path.Combine(root, text), "Subject: Text\r\n\r\nBody\r\n");
        File.WriteAllText(Path.Combine(root, "separator.msg"), "From ada@example.com Mon Mar  2 10:00:00 2026\nSubject: Text\n\nBody\n");
        using EmailStore store = EmailStore.Open(root);

        foreach (EmailStoreItemReference item in store.EnumerateItems()) {
            EmailDocument document = store.ReadItem(item).Document;
            bool isText = FileName(item).EndsWith(".msg", StringComparison.Ordinal);
            Assert.Equal(isText ? "Text" : "Draft", document.Subject);
            Assert.Equal(isText ? EmailFileFormat.Eml : EmailFileFormat.OutlookMsg, document.Format);
            Assert.Equal(isText, store.TryReadOriginalMessage(item, out _));
            // The time of a Maildir file is a received time, and a draft was never received.
            Assert.Equal(FileName(item) == "2.msg", document.ReceivedDate != null);
        }
        Assert.Equal(7, store.EnumerateItems().Count());
    });

    [Fact]
    public void TheLimitsOfTheStoreApplyToOutlookFiles() => WithFolder(root => {
        File.Copy(Native("plain"), Path.Combine(root, "a.msg"));
        File.Copy(Native("html"), Path.Combine(root, "b.msg"));
        using (EmailStore store = EmailStore.Open(root, new EmailStoreReaderOptions { MaxMessageBytes = 1024 })) {
            Assert.Equal(nameof(EmailStoreReaderOptions.MaxMessageBytes),
                Assert.Throws<OfficeLimitExceededException>(() => store.ReadItem(store.EnumerateItems().First())).LimitName);
        }
        Assert.Equal(nameof(EmailStoreReaderOptions.MaxDirectoryFiles),
            Assert.Throws<OfficeLimitExceededException>(() => EmailStore.Open(root, new EmailStoreReaderOptions { MaxDirectoryFiles = 1 })).LimitName);
    });

    private static string[] Describe(EmailStore store) => store.EnumerateItems().Select(item => {
        EmailStoreItemSummary summary = store.ReadSummary(item);
        EmailDocument document = store.ReadItem(item).Document;
        EmailStoreFolderInfo folder = store.Folders.Single(candidate => candidate.Id.Value == item.FolderId.Value);
        return string.Join("|", folder.Name, folder.SpecialFolderKind, folder.IsRoleFromSource, summary.Subject, summary.OutlookItemKind,
            summary.MessageClass, summary.IsRead, summary.HasAttachments, summary.SentAt?.UtcDateTime.ToString("O"), summary.ReceivedAt?.UtcDateTime.ToString("O"),
            document.MessageMetadata.FollowUp.Status, string.Join(",", document.MessageMetadata.Categories), document.Body.Text?.Trim());
    }).OrderBy(line => line, StringComparer.Ordinal).ToArray();

    private static EmailDocument Message(string subject) => new EmailDocument {
        Subject = subject, From = new EmailAddress("ada@example.com"), Date = Sent, Body = { Text = "Body of " + subject }
    };

    private static string FileName(EmailStoreItemReference item) => item.Id.Value.Split(':', '/').Last();

    private static string Native(string name) => Path.Combine(EmailTestRepository.FindRoot(), "Sources", "OfficeIMO.Email.Tests",
        "Corpora", "native-outlook-windows", name + ".msg");

    private static void WithFolder(Action<string> test) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-msg-folder-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            test(root);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}
