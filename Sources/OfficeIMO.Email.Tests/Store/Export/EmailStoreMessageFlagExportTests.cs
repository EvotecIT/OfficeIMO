using System.Text;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreMessageFlagExportTests {
    // Bits of the flags value that Apple Mail keeps after the message in an EMLX file.
    private static readonly (string Subject, int Flags)[] Messages = {
        ("unread", 0), ("read", 1), ("deleted", 1 | 1 << 1), ("answered", 1 | 1 << 2), ("flagged", 1 << 4),
        ("draft", 1 | 1 << 6), ("forwarded", 1 | 1 << 8), ("answered and forwarded", 1 | 1 << 2 | 1 << 8)
    };

    [Theory]
    [InlineData("emlx", EmailFileFormat.Eml)]
    [InlineData("emlx", EmailFileFormat.OutlookMsg)]
    [InlineData("maildir", EmailFileFormat.Eml)]
    [InlineData("maildir", EmailFileFormat.OutlookMsg)]
    [InlineData("maildir", EmailFileFormat.OutlookTemplate)]
    [InlineData("maildir", EmailFileFormat.Tnef)]
    [InlineData("mbox", EmailFileFormat.Eml)]
    [InlineData("mbox", EmailFileFormat.OutlookMsg)]
    [InlineData("pst", EmailFileFormat.Eml)]
    [InlineData("pst", EmailFileFormat.OutlookMsg)]
    public void MessageFilesKeepTheStateOfTheMailboxOrNameWhatIsLost(string source, EmailFileFormat format) => WithFolder(root => {
        using EmailStore store = CreateStore(root, source);
        string destination = Path.Combine(root, "messages");

        EmailStoreExportReport report = store.SaveAsMessages(destination, new EmailStoreExportOptions { Format = format });

        Assert.Equal(Messages.Length, report.ItemsWritten);
        // Only an EML folder opens as a store.
        using EmailStore? reopened = format == EmailFileFormat.Eml ? EmailStore.Open(destination) : null;
        foreach (EmailStoreExportEntry entry in report.Entries) {
            EmailDocument before = store.ReadItem(entry.Reference).Document;
            EmailDocument after = reopened == null ? EmailDocument.Load(entry.DestinationPath!) : reopened.EnumerateItems()
                .Select(item => reopened.ReadItem(item).Document).Single(document => document.Subject == before.Subject);
            // Outlook keeps one last action and has no deleted mark. An EML header has no forwarded mark.
            string[] lost = State(before).Where(flag => format == EmailFileFormat.Eml ? flag == "Forwarded"
                : flag == "Deleted" || flag == "Forwarded" && before.Subject == "answered and forwarded").ToArray();

            // Every template is an unsent message.
            Assert.Equal(State(before).Except(lost), State(after).Where(flag =>
                format != EmailFileFormat.OutlookTemplate || flag != "Draft" || before.MessageMetadata.IsDraft));
            Assert.All(lost, flag => Assert.Contains(entry.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission &&
                diagnostic.Message.Contains(flag, StringComparison.Ordinal)));
            if (lost.Length == 0) Assert.DoesNotContain(entry.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_FLAGS_NOT_WRITTEN");
        }
    });

    [Theory]
    [InlineData("X-Status: \n")]
    [InlineData("X-Status: FA\n")]
    public void EmlExportLeavesAHeaderThatAlreadyHasTheStateAsItIs(string status) => WithFolder(root => {
        string message = "Subject: Same\nStatus: RO\n" + status + "\nBody\n";
        string path = Path.Combine(root, "source.mbox");
        File.WriteAllText(path, "From a@example.com Mon Jan  5 09:30:00 2026\n" + message + "\n", new UTF8Encoding(false));
        using EmailStore store = EmailStore.Open(path);

        EmailStoreExportReport report = store.SaveAsMessages(Path.Combine(root, "messages"));

        Assert.Equal(message, File.ReadAllText(Assert.Single(report.Entries).DestinationPath!));
    });

    [Fact]
    public void OutlookFileKeepsExplicitFollowUpAndLastAction() {
        EmailDocument completed = EmailDocument.Create().Subject("Completed");
        completed.Properties[MboxStatusFlags.FlaggedProperty] = true;
        completed.Properties[MboxStatusFlags.ForwardedProperty] = true;
        completed.MessageMetadata.FollowUp.MarkComplete(new DateTimeOffset(2026, 1, 5, 0, 0, 0, TimeSpan.Zero));
        EmailDocument replied = EmailDocument.Create().Subject("Replied to all");
        replied.Properties[MboxStatusFlags.FlaggedProperty] = true;
        replied.Properties[MboxStatusFlags.ForwardedProperty] = true;
        replied.Mapi.Set(MboxStatusFlags.LastVerbExecuted, MboxStatusFlags.RepliedToAllVerb);

        Assert.Equal((OutlookFollowUpStatus.Complete, MboxStatusFlags.ForwardedVerb), Save(completed));
        Assert.Equal((OutlookFollowUpStatus.Flagged, MboxStatusFlags.RepliedToAllVerb), Save(replied));

        static (OutlookFollowUpStatus?, int?) Save(EmailDocument document) {
            EmailDocument saved = EmailDocument.Load(new EmailDocumentWriter().ToBytes(document, EmailFileFormat.OutlookMsg));
            return (saved.MessageMetadata.FollowUp.Status, saved.Mapi.GetNullableValue(MboxStatusFlags.LastVerbExecuted));
        }
    }

    private static string[] State(EmailDocument document) => new[] {
        (Name: "Read", IsSet: document.MessageMetadata.IsRead == true), (Name: "Draft", IsSet: document.MessageMetadata.IsDraft),
        (Name: "Flagged", IsSet: MboxStatusFlags.IsFlagged(document)), (Name: "Answered", IsSet: MboxStatusFlags.IsAnswered(document)),
        (Name: "Forwarded", IsSet: MboxStatusFlags.IsForwarded(document)),
        (Name: "Deleted", IsSet: MboxStatusFlags.IsSet(document, MboxStatusFlags.DeletedProperty))
    }.Where(static flag => flag.IsSet).Select(static flag => flag.Name).ToArray();

    private static EmailStore CreateStore(string root, string format) {
        string emlx = Path.Combine(root, "emlx");
        Directory.CreateDirectory(emlx);
        foreach ((string subject, int flags) in Messages) {
            string message = "From: a@example.com\r\nSubject: " + subject + "\r\nDate: Mon, 05 Jan 2026 09:30:00 +0000\r\n\r\nBody\r\n";
            File.WriteAllText(Path.Combine(emlx, subject + ".emlx"), message.Length + "\n" + message +
                "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<plist version=\"1.0\"><dict><key>flags</key><integer>" + flags +
                "</integer></dict></plist>\n", new UTF8Encoding(false));
        }
        if (format == "emlx") return EmailStore.Open(emlx);
        string path = Path.Combine(root, "source." + format);
        using (EmailStore source = EmailStore.Open(emlx)) {
            switch (format) {
                // Windows keeps the flags in the export manifest, other systems in the file name.
                case "maildir": source.SaveAsMaildirTree(path); break;
                case "mbox": source.SaveAsMbox(path); break;
                default: source.SaveAsPst(path, new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report }); break;
            }
        }
        return EmailStore.Open(path);
    }

    private static void WithFolder(Action<string> test) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-message-flags-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            test(root);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}
