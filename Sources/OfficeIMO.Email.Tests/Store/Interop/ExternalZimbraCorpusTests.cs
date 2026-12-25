using OfficeIMO.Email;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store.Tests;

public sealed class ExternalZimbraCorpusTests {
    // Exports written by Zimbra servers and published in the test data of Zimbra's own repositories.
    // Neither repository states a licence for them, so they are read from a local copy and never committed here.
    [EnvironmentFact("OFFICEIMO_EMAIL_ZIMBRA_CORPUS", requireDirectory: true)]
    public void ReadsPinnedServerExportsAndConvertsThemWithoutChangingTheSource() {
        // 2016: tasks and appointments whose content exists only in the description, and a named time zone without rules.
        Dictionary<string, EmailDocument> account = Read("account.tgz", "ea189352ddbd62a8f96785b02cb7ee960a316ef6e3e8f4477c74b3e08c8c2a39",
            messages: 4, contacts: 2, appointments: 1, tasks: 1, "EMAIL_STORE_ZIMBRA_ITEMS_UNSUPPORTED");
        Assert.False(account["Undelivered Mail Returned to Sender"].MessageMetadata.IsRead);
        Assert.Equal("test task body", account["test task"].Body.Text?.Trim());
        OutlookAppointment invite = account["Calendar|test invite"].Appointment!;
        Assert.Equal(new DateTimeOffset(2016, 4, 6, 4, 30, 0, TimeSpan.Zero), invite.Start!.Value.ToUniversalTime());
        Assert.Equal(TimeSpan.FromHours(1), invite.End!.Value - invite.Start.Value);
        Assert.NotNull(invite.Recurrence);

        // Nested folders, and read mail whose file mode says unread: the description decides. The published file fails its own
        // gzip checksum, and the damage lies in the last message; everything is still listed.
        Dictionary<string, EmailDocument> flags = Read("5-0-18.tgz", "852d5ef8254c5463257ef7d7fe5397a0d733815975674328a3a3f139340e0ce2",
            messages: 23, contacts: 3, appointments: 0, tasks: 0, "EMAIL_MIME_BASE64_INVALID", "EMAIL_MIME_BOUNDARY_NOT_CLOSED",
            "EMAIL_STORE_ZIMBRA_ARCHIVE_DAMAGED");
        Assert.Equal((true, true), (flags["flagged"].MessageMetadata.IsRead, MboxStatusFlags.IsFlagged(flags["flagged"])));
        Assert.Equal((true, true), (flags["replied"].MessageMetadata.IsRead, MboxStatusFlags.IsAnswered(flags["replied"])));
        Assert.True(MboxStatusFlags.IsForwarded(flags["forwarded"]));
        Assert.False(flags["unread"].MessageMetadata.IsRead);

        // 2011: names without item numbers, tags by number, saved searches listed twice and conversations.
        Dictionary<string, EmailDocument> old = Read("bug62552.tgz", "06a02277e44d2a5d6a93dae134af2ba2e200605a45374c36f74760e024a0d5c3",
            messages: 7, contacts: 1, appointments: 0, tasks: 0);
        Assert.Equal(new[] { "1" }, old["Service antivirus started on zqa-060.eng.vmware.com"].MessageMetadata.Categories);
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(1315384216), old["Daily mail report for 2011-09-06"].ReceivedDate);

        // A task with its stored invitation: a digest that holds the calendar part and an attachment.
        Dictionary<string, EmailDocument> task = Read("task01.tgz", "26a93ce947876ff2c227a013dd8a3bd91e83004c929b7382fe46b48c7b3288ba",
            messages: 0, contacts: 0, appointments: 0, tasks: 1);
        Assert.Equal("bug.patch", Assert.Single(task["test_task"].Attachments, attachment => !attachment.IsProjectedSemanticContent).FileName);
    }

    private static Dictionary<string, EmailDocument> Read(string name, string hash, int messages, int contacts, int appointments, int tasks,
        params string[] warnings) {
        string path = Path.Combine(Environment.GetEnvironmentVariable("OFFICEIMO_EMAIL_ZIMBRA_CORPUS")!, name);
        Assert.Equal(hash, Hash(path));
        var result = new Dictionary<string, EmailDocument>(StringComparer.Ordinal);
        using (EmailStoreSession session = EmailStoreSession.Open(path)) {
            Assert.Equal(EmailStoreFormat.ZimbraTgz, session.Format);
            var kinds = new List<OutlookItemKind>();
            foreach (EmailStoreItemReference reference in session.EnumerateItems()) {
                EmailDocument document = session.ReadItem(reference).Document;
                kinds.Add(document.OutlookItemKind);
                string subject = document.Subject ?? string.Empty;
                result[subject] = document;
                result[session.Folders.Single(folder => folder.Id.Value == reference.FolderId.Value).Name + "|" + subject] = document;
            }
            Assert.Equal((messages, contacts, appointments, tasks), (kinds.Count(kind => kind == OutlookItemKind.Message),
                kinds.Count(kind => kind == OutlookItemKind.Contact), kinds.Count(kind => kind == OutlookItemKind.Appointment),
                kinds.Count(kind => kind == OutlookItemKind.Task)));
            Assert.Equal(warnings, session.Diagnostics.Where(diagnostic => diagnostic.Severity != OfficeDiagnosticSeverity.Information)
                .Select(diagnostic => diagnostic.Code).Distinct().OrderBy(code => code, StringComparer.Ordinal));
        }

        string destination = Path.Combine(Path.GetTempPath(), "officeimo-zimbra-" + Guid.NewGuid().ToString("N") + ".tgz");
        try {
            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(path, destination, EmailStoreMailboxFormat.ZimbraTgz,
                options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.True(report.Committed);
            using EmailStoreSession written = EmailStoreSession.Open(destination);
            Assert.Equal(messages + contacts + appointments + tasks, written.EnumerateItems().Count());
        } finally {
            if (File.Exists(destination)) File.Delete(destination);
        }
        Assert.Equal(hash, Hash(path));
        return result;
    }

    private static string Hash(string path) {
        using SHA256 hash = SHA256.Create();
        return string.Concat(hash.ComputeHash(File.ReadAllBytes(path)).Select(value => value.ToString("x2", System.Globalization.CultureInfo.InvariantCulture)));
    }
}
