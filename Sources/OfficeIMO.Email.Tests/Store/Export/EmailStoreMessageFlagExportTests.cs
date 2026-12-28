using System.Text;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreMessageFlagExportTests {
    // Bits of the flags value that Apple Mail keeps after the message in an EMLX file.
    private static readonly (string Subject, int Flags, string[] State)[] Messages = {
        ("unread", 0, Array.Empty<string>()), ("read", 1, new[] { "Read" }), ("deleted", 1 | 1 << 1, new[] { "Read", "Deleted" }),
        ("answered", 1 | 1 << 2, new[] { "Read", "Answered" }), ("flagged", 1 << 4, new[] { "Flagged" }),
        ("draft", 1 | 1 << 6, new[] { "Read", "Draft" }), ("forwarded", 1 | 1 << 8, new[] { "Read", "Forwarded" }),
        ("answered and forwarded", 1 | 1 << 2 | 1 << 8, new[] { "Read", "Answered", "Forwarded" })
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
            string[] kept = Messages.Single(message => message.Subject == before.Subject).State;
            // What the source format itself has no place for.
            string[] missing = source == "mbox" ? new[] { "Forwarded" } : source != "pst" ? Array.Empty<string>()
                : kept.Contains("Answered") ? new[] { "Forwarded" } : new[] { "Deleted" };
            Assert.Equal(kept.Except(missing), State(before));
            string[] lost = State(before).Where(flag => format == EmailFileFormat.Eml ? flag == "Forwarded"
                : flag == "Deleted" || flag == "Forwarded" && before.Subject == "answered and forwarded").ToArray();

            // Every template is an unsent message.
            Assert.Equal(State(before).Except(lost), State(after).Where(flag =>
                format != EmailFileFormat.OutlookTemplate || flag != "Draft" || before.MessageMetadata.IsDraft));
            Assert.All(lost, flag => Assert.Contains(entry.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission &&
                diagnostic.Message.Contains(flag, StringComparison.Ordinal)));
            if (lost.Length == 0) Assert.DoesNotContain(entry.Diagnostics, diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None);
        }
    });

    [Theory]
    [InlineData("maildir", ".msg")]
    [InlineData("maildir", ".tnef")]
    [InlineData("maildir", ".eml")]
    [InlineData("mbox", ".msg")]
    [InlineData("mbox", ".eml")]
    [InlineData("emlx", ".msg")]
    [InlineData("emlx", ".eml")]
    public void SavingOneMailboxMessageNamesEachLostFlagOnce(string source, string extension) => WithFolder(root => {
        string[] flags = { "Flagged", "Answered", "Forwarded", "Deleted" };
        using EmailStore store = CreateStore(root, source);
        foreach (EmailStoreItemReference item in store.EnumerateItems()) {
            EmailDocument document = store.ReadItem(item).Document;
            string[] lost = State(document).Where(flag => extension != ".eml"
                ? flag == "Deleted" || flag == "Forwarded" && document.Subject == "answered and forwarded"
                // Only an mbox message has a header with its state, which the EML file keeps.
                : source != "mbox" && flags.Contains(flag)).ToArray();

            EmailSaveReport report = document.Save(Path.Combine(root, "saved" + extension), new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.Equal(lost, flags.SelectMany(flag => report.Diagnostics.Where(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission &&
                diagnostic.Message.Contains(flag, StringComparison.Ordinal)).Select(_ => flag)));
            string refused = Path.Combine(root, "refused" + extension);
            if (lost.Length == 0) document.Save(refused);
            else Assert.Throws<OfficeConversionException>(() => document.Save(refused));
            Assert.Equal(lost.Length == 0, File.Exists(refused));
            File.Delete(refused);
        }
    });

    [Theory]
    [InlineData("mbox", "Forwarded")]
    [InlineData("mboxtree", "Forwarded")]
    [InlineData("emlx", "Answered, Deleted, Flagged, Forwarded")]
    public void MailboxExportsNameTheFlagsTheyCannotHold(string target, string lost) => WithFolder(root => {
        using EmailStore store = CreateStore(root, "maildir");

        OfficeConversionReport report = Export("reported", OfficeLossPolicy.Report);

        OfficeDiagnostic[] losses = report.Diagnostics.Where(diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_FLAGS_NOT_WRITTEN").ToArray();
        Assert.Equal(lost.Split(new[] { ", " }, StringSplitOptions.None), new[] { "Answered", "Deleted", "Flagged", "Forwarded" }
            .Where(flag => losses.Any(loss => loss.Message.Contains(flag, StringComparison.Ordinal))));
        Assert.Throws<OfficeConversionException>(() => Export("refused", OfficeLossPolicy.Fail));

        OfficeConversionReport Export(string name, OfficeLossPolicy policy) {
            string destination = Path.Combine(root, name);
            return target switch {
                "mbox" => store.SaveAsMbox(destination + ".mbox", new EmailStoreMboxExportOptions { LossPolicy = policy }),
                "mboxtree" => store.SaveAsMboxTree(destination, new EmailStoreFolderExportOptions { LossPolicy = policy }),
                _ => store.SaveAsMailDirectory(destination, new EmailStoreMailDirectoryExportOptions {
                    Format = EmailStoreMailDirectoryFormat.Emlx, IncludeEmlxMetadata = false, LossPolicy = policy
                })
            };
        }
    });

    [Fact]
    public void AMaildirMessageDoesNotTakeItsFlagsFromAHeader() => WithFolder(root => {
        foreach (string directory in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(root, "mail", directory));
        const string message = "Subject: Sent with flags\nX-Status: AFD\n\nBody\n";
        File.WriteAllText(Path.Combine(root, "mail", "new", "1767605400.1.host.eml"), message);
        File.WriteAllText(Path.Combine(root, "loose.eml"), message);
        using EmailStore store = EmailStore.Open(root);

        Assert.Equal(new[] { "Answered, Deleted, Flagged", "" }, store.EnumerateItems().Select(item => string.Join(", ",
            State(store.ReadItem(item).Document).OrderBy(flag => flag, StringComparer.Ordinal))).OrderByDescending(flags => flags.Length));
    });

    [Fact]
    public void AppleMailLossNamesOnlyTheValuesWithoutAPlace() => WithFolder(root => {
        const string message = "Subject: Values\nDate: Mon, 05 Jan 2026 09:30:00 +0000\n\nBody\n";
        string path = Path.Combine(root, "source.emlx");
        // Highlighted, flagged and read, with a received time that no header has.
        File.WriteAllText(path, message.Length + "\n" + message + "<plist version=\"1.0\"><dict><key>flags</key><integer>" + (1L << 29 | 1 << 4 | 1) +
            "</integer><key>subject</key><string>Values</string><key>remote-id</key><string>42</string><key>vendor</key><string>value</string>" +
            "<key>date-received</key><integer>1767605400</integer></dict></plist>", new UTF8Encoding(false));
        using EmailStore store = EmailStore.Open(path);

        EmailStoreExportReport files = store.SaveAsMessages(Path.Combine(root, "messages"));
        EmailSaveReport saved = store.ReadItem(store.EnumerateItems().Single()).Document.Save(Path.Combine(root, "saved.eml"),
            new EmailSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.EndsWith(": text size, junk level or highlighting, vendor.", Loss(files), StringComparison.Ordinal);
        Assert.EndsWith(": date-received, text size, junk level or highlighting, vendor, Flagged flag.", Loss(saved), StringComparison.Ordinal);

        static string Loss(OfficeConversionReport report) =>
            Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_EMLX_METADATA_NOT_REPRESENTED").Message;
    });

    [Fact]
    public void ValuesOnlyTheAppleMailTrailerHasAreLostInACopyAndKeptInARebuiltMessage() => WithFolder(root => {
        // An mbox file would change the line ends of this attachment, so the message is written again.
        const string message = "From: a@example.com\r\nMIME-Version: 1.0\r\nContent-Type: application/octet-stream; name=data.bin\r\n" +
            "Content-Disposition: attachment; filename=data.bin\r\n\r\none\r\ntwo\r\n";
        string path = Path.Combine(root, "source.emlx");
        File.WriteAllText(path, message.Length + "\n" + message + "<plist version=\"1.0\"><dict><key>subject</key><string>Only here</string>" +
            "<key>date-sent</key><integer>1767605400</integer><key>message-id</key><string>only@example.com</string></dict></plist>", new UTF8Encoding(false));
        using EmailStore store = EmailStore.Open(path);

        EmailStoreExportReport copied = store.SaveAsMessages(Path.Combine(root, "messages"));
        store.SaveAsMbox(Path.Combine(root, "rebuilt.mbox"), new EmailStoreMboxExportOptions { LossPolicy = OfficeLossPolicy.Fail });

        Assert.Contains(copied.Diagnostics, diagnostic => diagnostic.Message.EndsWith(": date-sent, message-id, subject.", StringComparison.Ordinal));
        using EmailStore mailbox = EmailStore.Open(Path.Combine(root, "rebuilt.mbox"));
        EmailDocument rebuilt = mailbox.ReadItem(Assert.Single(mailbox.EnumerateItems())).Document;
        Assert.Equal(("Only here", DateTimeOffset.FromUnixTimeSeconds(1767605400), "only@example.com"), (rebuilt.Subject, rebuilt.Date, rebuilt.MessageId));
    });

    [Theory]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    [InlineData(null)]
    public void AFlagFromTheMailboxKeepsRawFollowUpProperties(EmailFileFormat? messageFile) => WithFolder(root => {
        var due = new DateTimeOffset(2026, 1, 9, 0, 0, 0, TimeSpan.Zero);
        EmailDocument document = EmailDocument.Create().Subject("Raw follow-up");
        document.Properties[MboxStatusFlags.FlaggedProperty] = true;
        document.Mapi.Set(MapiKnownProperties.PidLid.FlagRequest, "Call back");
        document.Mapi.Set(MapiKnownProperties.PidLid.TaskDueDate, due);
        document.Mapi.Set(MapiKnownProperties.PidTag.FollowupIcon, (int)OutlookFollowUpIcon.Blue);

        OutlookFollowUp saved = Save().MessageMetadata.FollowUp;

        Assert.Equal((OutlookFollowUpStatus.Flagged, "Call back", due, OutlookFollowUpIcon.Blue), (saved.Status, saved.Request, saved.Due, saved.Icon));

        EmailDocument Save() {
            if (messageFile is EmailFileFormat format) return EmailDocument.Load(new EmailDocumentWriter().ToBytes(document, format));
            string path = Path.Combine(root, "raw.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddItem(writer.AddFolder("Inbox"), document);
                writer.Complete();
            }
            using EmailStore store = EmailStore.Open(path);
            return store.ReadItem(store.EnumerateItems().Single()).Document;
        }
    });

    [Fact]
    public void EmlExportOfOutlookItemsStillNamesWhatAFlagDoesNotSay() => WithFolder(root => {
        string path = Path.Combine(root, "source.pst");
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
            EmailStoreFolderId folder = writer.AddFolder("Inbox");
            EmailDocument due = EmailDocument.Create().Subject("due");
            due.MessageMetadata.FollowUp.SetFlagged(due: new DateTimeOffset(2026, 1, 9, 0, 0, 0, TimeSpan.Zero), icon: OutlookFollowUpIcon.Red);
            EmailDocument completed = EmailDocument.Create().Subject("completed");
            completed.MessageMetadata.FollowUp.MarkComplete(new DateTimeOffset(2026, 1, 5, 0, 0, 0, TimeSpan.Zero));
            EmailDocument repliedToAll = EmailDocument.Create().Subject("replied to all");
            repliedToAll.Mapi.Set(MboxStatusFlags.LastVerbExecuted, MboxStatusFlags.RepliedToAllVerb);
            foreach (EmailDocument document in new[] { due, completed, repliedToAll }) writer.AddItem(folder, document);
            writer.Complete();
        }
        using EmailStore store = EmailStore.Open(path);

        string[] losses = store.SaveAsMessages(Path.Combine(root, "messages")).Entries.Select(entry => Assert.Single(entry.Diagnostics,
            diagnostic => diagnostic.Code == EmailDiagnosticCodes.SourceMetadataNotRepresentedInEml).Message).ToArray();

        Assert.Contains("PidLidTaskDueDate", losses[0], StringComparison.Ordinal);
        Assert.DoesNotContain("PidTagFlagStatus", losses[0], StringComparison.Ordinal);
        Assert.Contains("PidTagFlagStatus", losses[1], StringComparison.Ordinal);
        Assert.Contains("0x1081", losses[2], StringComparison.Ordinal);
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

        EmailDocument raw = EmailDocument.Create().Subject("Raw property");
        raw.Properties[MboxStatusFlags.FlaggedProperty] = true;
        raw.Properties[MboxStatusFlags.ForwardedProperty] = true;
        raw.Mapi.Set(MapiKnownProperties.PidTag.FlagStatus, (int)OutlookFollowUpStatus.Complete);

        Assert.Equal((OutlookFollowUpStatus.Complete, MboxStatusFlags.ForwardedVerb), Save(completed));
        Assert.Equal((OutlookFollowUpStatus.Complete, MboxStatusFlags.ForwardedVerb), Save(raw));
        Assert.Equal((OutlookFollowUpStatus.Flagged, MboxStatusFlags.RepliedToAllVerb), Save(replied, OfficeLossPolicy.Report));

        // The reply to all leaves no place for the forwarded mark.
        static (OutlookFollowUpStatus?, int?) Save(EmailDocument document, OfficeLossPolicy policy = OfficeLossPolicy.Fail) {
            EmailDocument saved = EmailDocument.Load(new EmailDocumentWriter(new EmailSaveOptions { LossPolicy = policy }).ToBytes(document, EmailFileFormat.OutlookMsg));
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
        foreach ((string subject, int flags, _) in Messages) {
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
