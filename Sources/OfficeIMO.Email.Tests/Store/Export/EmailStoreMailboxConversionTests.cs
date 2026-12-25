using System.Text;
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
                EmailStoreFolderId inbox = writer.AddFolder("Inbox");
                EmailStoreFolderId projects = writer.AddFolder("Projects", inbox);
                writer.AddFolder("Empty");
                writer.AddItem(inbox, Message("Read and flagged", FirstDate, read: true, flagged: true));
                writer.AddItem(projects, Message("Unread child", SecondDate, read: false, flagged: false));
                writer.Complete();
            }
            string destination = Path.Combine(root, "converted");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(pst, destination, format,
                options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report });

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
            Assert.False(second.MessageMetadata.IsRead == true);
            if (format == EmailStoreMailboxFormat.Maildir && Array.IndexOf(Path.GetInvalidFileNameChars(), ':') >= 0) {
                // Without the ':2,' suffix the flags travel in the export manifest, and the report says so.
                Assert.Contains(report.NativeDiagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_MAILDIR_FLAGS_MANIFEST_ONLY");
                Assert.Contains(File.ReadLines(Path.Combine(destination, "officeimo-email-store-export.tsv")),
                    line => line.Split('\t')[7] == "FS");
            }
            Assert.True(first.Properties["Emlx:Flag:Flagged"] is true);
            Assert.Contains(reopened.Folders, folder => folder.Name.StartsWith("Empty", StringComparison.Ordinal));

            string childFolder = FolderPath(reopened, reopened.EnumerateItems()
                .Single(reference => reopened.ReadSummary(reference).Subject == "Unread child").FolderId.Value);
            string parentFolder = FolderPath(reopened, reopened.EnumerateItems()
                .Single(reference => reopened.ReadSummary(reference).Subject == "Read and flagged").FolderId.Value);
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

    [Theory]
    [InlineData(OfficeLossPolicy.Report)]
    [InlineData(OfficeLossPolicy.Fail)]
    public void PstConvertsToAZimbraArchiveAndReportsStateItCannotHold(OfficeLossPolicy policy) {
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst");
            string longSubject = "Unread " + string.Concat(Enumerable.Repeat("żółć/", 40));
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                EmailStoreFolderId inbox = writer.AddFolder("Inbox");
                writer.AddItem(inbox, Message("Read and flagged", FirstDate, read: true, flagged: true));
                writer.AddItem(writer.AddFolder("A/B", inbox), Message(longSubject, SecondDate, read: false, flagged: false));
                writer.AddItem(writer.AddFolder("People", containerClass: "IPF.Contact"), new EmailDocument {
                    OutlookItemKind = OutlookItemKind.Contact, MessageClass = "IPM.Contact", Subject = "Ann Lee",
                    Contact = new OutlookContact { DisplayName = "Ann Lee", GivenName = "Ann", Surname = "Lee" }
                });
                writer.AddItem(writer.AddFolder("Plans", containerClass: "IPF.Appointment"), new EmailDocument {
                    OutlookItemKind = OutlookItemKind.Appointment, MessageClass = "IPM.Appointment", Subject = "Call",
                    Appointment = new OutlookAppointment { Start = FirstDate, End = FirstDate.AddHours(1), Location = "Room 1" }
                });
                writer.AddFolder("Empty");
                writer.Complete();
            }
            string destination = Path.Combine(root, "mailbox.tgz");

            EmailStoreMailboxConversionReport report = Convert(pst, destination, EmailStoreMailboxFormat.ZimbraTgz,
                new EmailStoreMailboxConversionOptions { LossPolicy = policy });

            if (policy == OfficeLossPolicy.Fail) {
                Assert.False(report.Committed);
                Assert.Equal(new[] { "source.pst" }, Directory.GetFileSystemEntries(root).Select(Path.GetFileName));
                return;
            }
            AssertCommitted(report);
            Assert.Equal(4, report.SucceededCount);
            // The flag has no place in the archive.
            Assert.Contains(report.Folders.SelectMany(folder => folder.Diagnostics), diagnostic =>
                diagnostic.Code == "EMAIL_STORE_ZIMBRA_STATE_NOT_WRITTEN" && diagnostic.Message.Contains("flagged", StringComparison.Ordinal));
            Assert.Throws<IOException>(() => EmailStoreConverter.ConvertMailbox(pst, destination, EmailStoreMailboxFormat.ZimbraTgz));

            // Zimbra's own reader knows GNU long names, not pax headers.
            using (var tar = new MemoryStream()) {
                using (var gzip = new System.IO.Compression.GZipStream(File.OpenRead(destination), System.IO.Compression.CompressionMode.Decompress)) gzip.CopyTo(tar);
                string raw = Encoding.UTF8.GetString(tar.ToArray());
                Assert.Contains("././@LongLink", raw, StringComparison.Ordinal);
                Assert.DoesNotContain("PaxHeaders", raw, StringComparison.Ordinal);
            }
            using EmailStoreSession reopened = EmailStoreSession.Open(destination);
            Dictionary<string, EmailDocument> documents = ReadAll(reopened);
            Assert.Equal(EmailStoreFormat.ZimbraTgz, reopened.Format);
            Assert.Equal(4, documents.Count);
            Assert.True(documents["Read and flagged"].MessageMetadata.IsRead);
            Assert.False(documents[longSubject].MessageMetadata.IsRead);
            Assert.Equal(SecondDate, documents[longSubject].Date);
            Assert.Equal("Lee", documents["Ann Lee"].Contact!.Surname);
            Assert.Equal((FirstDate, "Room 1"), (documents["Call"].Appointment!.Start!.Value.ToUniversalTime(), documents["Call"].Appointment!.Location));
            Assert.Contains(reopened.Folders, folder => folder.Name == "Empty");
            string nested = FolderPath(reopened, reopened.EnumerateItems()
                .Single(reference => reopened.ReadSummary(reference).Subject == longSubject).FolderId.Value);
            Assert.EndsWith("Inbox/A_B", nested, StringComparison.Ordinal);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void ZimbraArchiveKeepsSystemNamesFreeAndReportsDatesItCannotHold() {
        string root = CreateRoot();
        try {
            string source = Path.Combine(root, "source.tgz");
            // The cleaned name of this folder is the name of the built-in Inbox, which the source does not have.
            File.WriteAllBytes(source, new ZimbraExportBuilder().Folder(300, "Inbox.")
                .Item(5, 257, "Inbox./One.eml", Encoding.ASCII.GetBytes("Subject: One\r\n\r\nBody\r\n"),
                    new Dictionary<string, object?> { ["folder_id"] = 300, ["subject"] = "One", ["date"] = new DateTimeOffset(2250, 1, 1, 0, 0, 0, TimeSpan.Zero).ToUnixTimeSeconds() })
                .ToTgz());
            string destination = Path.Combine(root, "copy.tgz");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(source, destination, EmailStoreMailboxFormat.ZimbraTgz);

            Assert.Single(report.Folders.SelectMany(folder => folder.Diagnostics), diagnostic => diagnostic.Code == "EMAIL_STORE_ZIMBRA_DATE_NOT_WRITTEN");
            using EmailStoreSession copy = EmailStoreSession.Open(destination);
            Assert.Equal(EmailStoreSpecialFolderKind.Unknown, Assert.Single(copy.Folders).SpecialFolderKind);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void CalendarsAndContactsKeepUnmodeledPropertiesOrReportThem() {
        string root = CreateRoot();
        try {
            static string Calendar(string uid) => "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:test\r\nX-WR-CALNAME:Team " + uid +
                "\r\nBEGIN:VEVENT\r\nUID:" + uid + "\r\nDTSTART:20260105T090000Z\r\nSUMMARY:Call\r\nX-CUSTOM:kept-" + uid + "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n";
            // Zimbra names the calendar part of a stored appointment.
            static byte[] Stored(string uid) => Encoding.ASCII.GetBytes(
                "Subject: Call\r\nMIME-Version: 1.0\r\nContent-Type: text/calendar; charset=utf-8; name=meeting.ics\r\n\r\n" + Calendar(uid));
            string source = Path.Combine(root, "source.tgz");
            File.WriteAllBytes(source, new ZimbraExportBuilder()
                .Member("Calendar/all.ics", Encoding.ASCII.GetBytes(Calendar("file")))
                .Member("Contacts/all.vcf", Encoding.ASCII.GetBytes("BEGIN:VCARD\r\nVERSION:3.0\r\nN:Lee;Ann\r\nFN:Ann Lee\r\nX-CUSTOM:kept-card\r\nEND:VCARD\r\n"))
                .Item(11, 280, "Calendar/Call.appt", Stored("stored"))
                .Item(11, 281, "Calendar/Tagged.appt", Stored("tagged"), new Dictionary<string, object?> { ["TagNames"] = "Work" })
                .Item(6, 270, "Contacts/Bob", null, encoded: ZimbraExportBuilder.Encode(new Dictionary<string, object> {
                    ["fld"] = new Dictionary<string, object> { ["firstName"] = "Bob", ["favouriteColour"] = "green" } }))
                .ToTgz());
            string destination = Path.Combine(root, "copy.tgz");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(source, destination, EmailStoreMailboxFormat.ZimbraTgz);

            AssertCommitted(report);
            string written = ReadGzip(destination);
            Assert.All(new[] { "X-WR-CALNAME:Team file", "X-CUSTOM:kept-file", "X-CUSTOM:kept-card", "X-CUSTOM:kept-stored", "CATEGORIES:Work" },
                line => Assert.Contains(line, written, StringComparison.Ordinal));
            // The stored calendar has no place for the tag, so that one is regenerated.
            string[] codes = report.Folders.SelectMany(folder => folder.Diagnostics).Select(diagnostic => diagnostic.Code).ToArray();
            Assert.Single(codes, code => code == "EMAIL_MIME_SEMANTIC_CONTENT_CHANGED");
            Assert.Single(codes, code => code == "EMAIL_ZIMBRA_CONTACT_FIELDS_NOT_REPRESENTED");
            // Every other output leaves out the same contact field.
            foreach (EmailStoreMailboxFormat format in new[] { EmailStoreMailboxFormat.Mbox, EmailStoreMailboxFormat.Maildir }) {
                EmailStoreMailboxConversionReport other = EmailStoreConverter.ConvertMailbox(source, Path.Combine(root, format.ToString()), format);
                Assert.Single(other.Folders.SelectMany(folder => folder.Diagnostics), diagnostic => diagnostic.Code == "EMAIL_ZIMBRA_CONTACT_FIELDS_NOT_REPRESENTED");
            }
        } finally {
            Directory.Delete(root, recursive: true);
        }

        static string ReadGzip(string path) {
            using var gzip = new System.IO.Compression.GZipStream(File.OpenRead(path), System.IO.Compression.CompressionMode.Decompress);
            using var reader = new StreamReader(gzip, Encoding.UTF8);
            return reader.ReadToEnd();
        }
    }

    [Fact]
    public void OutputLimitCoversTheWrittenZimbraArchive() {
        string root = CreateRoot();
        try {
            string source = Path.Combine(root, "source.tgz");
            File.WriteAllBytes(source, new ZimbraExportBuilder().Folder(2, "Inbox")
                .Item(5, 257, "Inbox/One.eml", Encoding.ASCII.GetBytes("Subject: One\r\n\r\n" + new string('x', 200_000) + "\r\n"),
                    new Dictionary<string, object?> { ["folder_id"] = 2 }).ToTgz());
            string empty = Path.Combine(root, "empty.tgz");
            File.WriteAllBytes(empty, new ZimbraExportBuilder().Folder(2, "Inbox").ToTgz());
            string destination = Path.Combine(root, "copy.tgz");

            // Folder headers and the end of the archive count too.
            Assert.Throws<OfficeLimitExceededException>(() => EmailStoreConverter.ConvertMailbox(empty, destination, EmailStoreMailboxFormat.ZimbraTgz,
                options: new EmailStoreMailboxConversionOptions { MaxOutputBytes = 10 }));
            Assert.Equal(2, Directory.GetFileSystemEntries(root).Length);
            // The message is larger than the limit, but its compressed archive is not.
            AssertCommitted(EmailStoreConverter.ConvertMailbox(source, destination, EmailStoreMailboxFormat.ZimbraTgz,
                options: new EmailStoreMailboxConversionOptions { MaxOutputBytes = 50_000 }));
            Assert.InRange(new FileInfo(destination).Length, 1, 50_000);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(EmailStoreMailboxFormat.Mbox)]
    [InlineData(EmailStoreMailboxFormat.Maildir)]
    [InlineData(EmailStoreMailboxFormat.ZimbraTgz)]
    public void CancellingFromTheLastProgressReportPublishesNothing(EmailStoreMailboxFormat format) {
        string root = CreateRoot();
        try {
            string source = Path.Combine(root, "source.tgz");
            File.WriteAllBytes(source, new ZimbraExportBuilder().Member("Inbox/One.eml", Encoding.ASCII.GetBytes("Subject: One\r\n\r\nBody\r\n")).ToTgz());
            using var cancellation = new CancellationTokenSource();

            Assert.ThrowsAny<OperationCanceledException>(() => EmailStoreConverter.ConvertMailbox(source, Path.Combine(root, "copy"), format,
                options: new EmailStoreMailboxConversionOptions { Progress = new CancellingProgress(cancellation) }, cancellationToken: cancellation.Token));

            Assert.Single(Directory.GetFileSystemEntries(root));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private sealed class CancellingProgress : IProgress<OfficeProgress> {
        private readonly CancellationTokenSource _cancellation;
        internal CancellingProgress(CancellationTokenSource cancellation) => _cancellation = cancellation;
        public void Report(OfficeProgress value) => _cancellation.Cancel();
    }

    [Fact]
    public void ZimbraExportConvertsWithFlagsToMbox() {
        string root = CreateRoot();
        try {
            string source = Path.Combine(root, "source.tgz");
            File.WriteAllBytes(source, new ZimbraExportBuilder().Folder(2, "Inbox", view: 5)
                .Item(5, 257, "Inbox/0000000257-One.eml", Encoding.ASCII.GetBytes("From: a@example.com\r\nSubject: One\r\n\r\nBody\r\n"),
                    new Dictionary<string, object?> { ["folder_id"] = 2, ["subject"] = "One", ["FlagStr"] = "rf" })
                .ToTgz());
            string destination = Path.Combine(root, "out");

            AssertCommitted(EmailStoreConverter.ConvertMailbox(source, destination, EmailStoreMailboxFormat.Mbox));

            using EmailStoreSession reopened = EmailStoreSession.Open(destination);
            EmailDocument document = ReadAll(reopened)["One"];
            Assert.True(document.MessageMetadata.IsRead);
            Assert.True(document.Properties["Emlx:Flag:Answered"] is true && document.Properties["Emlx:Flag:Flagged"] is true);
            Assert.Equal(ZimbraExportBuilder.Date, document.ReceivedDate);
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
            } else {
                // Without the manifest nothing holds the flags, so a conversion that allows no loss is refused.
                EmailStoreMailboxConversionReport refused = Convert(mbox, Path.Combine(root, "no-manifest"), EmailStoreMailboxFormat.Maildir,
                    new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Fail, WriteMaildirManifest = false });
                Assert.False(refused.Committed);
                Assert.True(refused.HasLoss);
            }
            AssertCommitted(EmailStoreConverter.ConvertMailbox(maildir, back, EmailStoreMailboxFormat.Mbox));

            using EmailStoreSession reopened = EmailStoreSession.Open(back);
            Dictionary<string, EmailDocument> documents = ReadAll(reopened);
            Assert.Equal(2, documents.Count);
            EmailDocument answered = documents["Answered"];
            Assert.True(answered.MessageMetadata.IsRead);
            Assert.True(answered.Properties["Emlx:Flag:Answered"] is true);
            Assert.True(answered.Properties["Emlx:Flag:Flagged"] is true);
            EmailDocument deleted = documents["Deleted"];
            Assert.False(deleted.MessageMetadata.IsRead == true);
            Assert.True(deleted.Properties["Emlx:Flag:Deleted"] is true);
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

            Assert.Throws<IOException>(() => EmailStoreConverter.ConvertMailbox(mbox, destination, EmailStoreMailboxFormat.Mbox));

            Assert.Equal(new[] { "keep.txt" }, Directory.GetFileSystemEntries(destination).Select(Path.GetFileName));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(EmailStoreMailboxFormat.Mbox)]
    [InlineData(EmailStoreMailboxFormat.Maildir)]
    public void ConversionValidatesTheSourceOnlyAtTheEndsOfTheScan(EmailStoreMailboxFormat format) {
        string root = CreateRoot();
        try {
            var text = new StringBuilder();
            for (int index = 0; index < 20; index++) {
                text.Append("From a@example.com Mon Jan  5 09:30:00 2026\nSubject: Message ")
                    .Append(index).Append("\n\n").Append('x', 400).Append("\n\n");
            }
            byte[] archive = Encoding.ASCII.GetBytes(text.ToString());
            using var stream = new CountingReadStream(archive);
            using EmailStoreSession session = EmailStoreSession.Open(stream, "source.mbox");
            stream.BytesRead = 0;

            EmailStoreMailboxConversionReport report = session.ConvertMailbox(Path.Combine(root, "out"), format);

            AssertCommitted(report);
            Assert.Equal(20, report.SucceededCount);
            Assert.True(stream.BytesRead < archive.Length * 8L,
                $"Conversion read {stream.BytesRead} bytes from a {archive.Length}-byte archive.");
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MboxConversionKeepsStoreReceivedTimeWithoutLoss() {
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst");
            DateTimeOffset received = FirstDate.AddMinutes(5);
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                EmailDocument message = Message("Delivered", FirstDate, read: true, flagged: false);
                message.ReceivedDate = received;
                writer.AddItem(writer.AddFolder("Inbox"), message);
                writer.Complete();
            }
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(pst, destination,
                EmailStoreMailboxFormat.Mbox,
                options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report });

            AssertCommitted(report);
            Assert.DoesNotContain(report.Folders.SelectMany(folder => folder.Diagnostics), diagnostic =>
                diagnostic.Code.StartsWith("EMAIL_STORE_EXPORT_RECEIVED_TIME", StringComparison.Ordinal));
            using EmailStoreSession reopened = EmailStoreSession.Open(destination);
            Assert.Equal(received, ReadAll(reopened)["Delivered"].ReceivedDate);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(OfficeLossPolicy.Fail, false)]
    [InlineData(OfficeLossPolicy.Report, true)]
    public void LossPolicyDecidesWhetherTruncatedOutputIsCommitted(OfficeLossPolicy policy, bool committed) {
        string root = CreateRoot();
        try {
            string mbox = WriteTwoMessageMbox(root);
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report = Convert(mbox, destination,
                EmailStoreMailboxFormat.Maildir, new EmailStoreMailboxConversionOptions {
                    LossPolicy = policy,
                    MaxItems = 1
                });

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
    [InlineData(OfficeLossPolicy.Report)]
    [InlineData(OfficeLossPolicy.Fail)]
    public void MaildirFlagsBecomeMboxHeadersAndInvalidatedSignaturesFollowLossPolicy(OfficeLossPolicy policy) {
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

            EmailStoreMailboxConversionReport report = Convert(maildir, destination,
                EmailStoreMailboxFormat.Mbox, new EmailStoreMailboxConversionOptions { LossPolicy = policy });

            if (policy == OfficeLossPolicy.Fail) {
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

    [Fact]
    public void ConversionKeepsBccRecipients() {
        string root = CreateRoot();
        try {
            string source = Path.Combine(root, "source.mbox");
            File.WriteAllText(source,
                "From a@example.com Mon Jan  5 09:30:00 2026\n" +
                "From: a@example.com\nTo: b@example.com\nBcc: hidden@example.com\nSubject: Sent\n\nBody\n",
                new UTF8Encoding(false));
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(source, destination,
                EmailStoreMailboxFormat.Maildir, options: new EmailStoreMailboxConversionOptions());

            AssertCommitted(report);
            string message = Assert.Single(Directory.GetFiles(destination, "*", SearchOption.AllDirectories),
                path => path.Contains(Path.DirectorySeparatorChar + "new" + Path.DirectorySeparatorChar) ||
                        path.Contains(Path.DirectorySeparatorChar + "cur" + Path.DirectorySeparatorChar));
            Assert.Contains("hidden@example.com", File.ReadAllText(message), StringComparison.Ordinal);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void RepeatedXStatusHeadersKeepEveryFlag() {
        string root = CreateRoot();
        try {
            string source = Path.Combine(root, "source.mbox");
            File.WriteAllText(source,
                "From a@example.com Mon Jan  5 09:30:00 2026\n" +
                "Subject: Twice\nStatus: RO\nX-Status: AT\nX-Status: F\n\nBody\n", new UTF8Encoding(false));
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report =
                EmailStoreConverter.ConvertMailbox(source, destination, EmailStoreMailboxFormat.Mbox);

            AssertCommitted(report);
            string[] lines = File.ReadAllLines(Assert.Single(report.Folders, folder => folder.SucceededCount == 1).DestinationPath);
            Assert.Equal(new[] { "X-Status: AFT" }, lines.Where(line => line.StartsWith("X-Status:", StringComparison.OrdinalIgnoreCase)));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MboxTreeEscapesWindowsDeviceFolderNames() {
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                writer.AddItem(writer.AddFolder("Aux"), Message("In aux", FirstDate, read: true, flagged: false));
                writer.AddFolder("com1");
                writer.AddFolder("Console");
                writer.Complete();
            }
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report =
                EmailStoreConverter.ConvertMailbox(pst, destination, EmailStoreMailboxFormat.Mbox,
                    options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report });

            AssertCommitted(report);
            string[] directories = report.Folders.Select(folder => Path.GetFileName(Path.GetDirectoryName(folder.DestinationPath))!).ToArray();
            Assert.Contains("_Aux.mbox", directories);
            Assert.Contains("_com1.mbox", directories);
            Assert.Contains("Console.mbox", directories);
            Assert.Equal(1, report.SucceededCount);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(EmailStoreMailboxFormat.Mbox)]
    [InlineData(EmailStoreMailboxFormat.Maildir)]
    public void FolderNamesKeepWhatFileSystemsAllowAndOthersAreReported(EmailStoreMailboxFormat format) {
        const string kept = "Faktury & R\u00F3\u017Cne (2024) \u0939\u093F\u0928\u094D\u0926\u0940 \u0E17\u0E35\u0E48 \U0001F4C1";
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                writer.AddItem(writer.AddFolder(kept), Message("Kept name", FirstDate, read: true, flagged: false));
                writer.AddItem(writer.AddFolder("../Q1:Q2\u202E."), Message("Changed name", FirstDate, read: true, flagged: false));
                writer.AddFolder("KEPT");
                writer.AddFolder("kept");
                writer.Complete();
            }
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(pst, destination, format,
                options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report });

            AssertCommitted(report);
            string[] directories = report.Folders.Select(folder => format == EmailStoreMailboxFormat.Mbox
                ? Path.GetDirectoryName(folder.DestinationPath)! : folder.DestinationPath).ToArray();
            Assert.Contains(directories, directory => Path.GetFileName(directory).StartsWith(kept, StringComparison.Ordinal));
            Assert.All(directories, directory => {
                Assert.True(Directory.Exists(directory));
                Assert.StartsWith(destination, Path.GetFullPath(directory), StringComparison.Ordinal);
            });
            Assert.Equal(directories.Length, directories.Distinct(StringComparer.OrdinalIgnoreCase).Count());
            EmailStoreDiagnostic[] renamed = report.Folders.SelectMany(folder => folder.Diagnostics).Concat(report.NativeDiagnostics)
                .Where(diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_FOLDER_RENAMED").ToArray();
            Assert.Single(renamed, diagnostic => diagnostic.Message.Contains("../Q1:Q2"));
            Assert.DoesNotContain(renamed, diagnostic => diagnostic.Message.Contains("Faktury"));

            using EmailStoreSession reopened = EmailStoreSession.Open(destination);
            Assert.Single(reopened.Folders, folder => folder.Name.StartsWith(kept, StringComparison.Ordinal));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MaildirKeepsOriginalFolderNamesAndRoles() {
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                writer.AddItem(writer.AddFolder("Gesendet: 2024/25", EmailStoreSpecialFolderKind.SentItems, containerClass: "IPF.Note"),
                    Message("Sent", FirstDate, read: true, flagged: false));
                writer.AddFolder("Tab\tline\r\nand \\t backslash");
                writer.Complete();
            }
            string destination = Path.Combine(root, "out");
            EmailStoreConverter.ConvertMailbox(pst, destination, EmailStoreMailboxFormat.Maildir,
                options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report });

            using EmailStoreSession reopened = EmailStoreSession.Open(destination);
            EmailStoreFolderInfo sent = Assert.Single(reopened.Folders, folder => folder.Name == "Gesendet: 2024/25");
            Assert.Equal(EmailStoreSpecialFolderKind.SentItems, sent.SpecialFolderKind);
            Assert.Equal(1, sent.ItemCount);
            Assert.Single(reopened.Folders, folder => folder.Name == "Tab\tline\r\nand \\t backslash");
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MaildirRestoresDeclaredFolderRolesInAPst(bool merge) {
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst"), maildir = Path.Combine(root, "maildir"), result = Path.Combine(root, "result.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                writer.AddItem(writer.AddFolder("Gesendet: 2024/25", EmailStoreSpecialFolderKind.SentItems, containerClass: "IPF.Note"),
                    Message("Sent", FirstDate, read: true, flagged: false));
                // Only the name looks like a default folder, so the new PST must not make it one.
                writer.AddItem(writer.AddFolder("Drafts"), Message("Draft", FirstDate, read: true, flagged: false));
                writer.Complete();
            }
            EmailStoreConverter.ConvertMailbox(pst, maildir, EmailStoreMailboxFormat.Maildir,
                options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report });

            if (merge) {
                EmailStoreConverter.MergeToPst(new[] { new EmailStoreMergeSource(maildir) }, result, new EmailStorePstMergeOptions());
            } else {
                EmailStoreConverter.ConvertToPst(maildir, result,
                    conversionOptions: new EmailStorePstConversionOptions { LossPolicy = OfficeLossPolicy.Report });
            }

            using EmailStoreSession reopened = EmailStoreSession.Open(result);
            EmailStoreFolderInfo sent = Assert.Single(reopened.Folders, folder => folder.Name == "Gesendet: 2024/25");
            Assert.Equal(EmailStoreSpecialFolderKind.SentItems, sent.SpecialFolderKind);
            Assert.Equal(EmailStoreFolderClassificationSource.SourceIdentifier, sent.ClassificationSource);
            Assert.Equal(EmailStoreFolderClassificationSource.DisplayName,
                Assert.Single(reopened.Folders, folder => folder.Name == "Drafts").ClassificationSource);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData("1980-06-01T00:00:00Z", true)]
    [InlineData("1975-03-04T05:06:07Z", true)]
    // Archives without file times leave the start of a time scale.
    [InlineData("1980-01-01T00:00:00Z", false)]
    [InlineData("1970-01-01T00:00:00Z", false)]
    public void MaildirFileTimesOfOldMessagesAreReceivedTimes(string fileTime, bool isKnown) {
        DateTimeOffset time = DateTimeOffset.Parse(fileTime, System.Globalization.CultureInfo.InvariantCulture);
        string root = CreateRoot();
        try {
            foreach (string directory in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(root, "Inbox", directory));
            string path = Path.Combine(root, "Inbox", "new", "message");
            File.WriteAllText(path, "Subject: Old\r\n\r\nBody");
            File.SetLastWriteTimeUtc(path, time.UtcDateTime);

            using EmailStoreSession session = EmailStoreSession.Open(root);

            Assert.Equal(isKnown ? time : (DateTimeOffset?)null, ReadAll(session)["Old"].ReceivedDate);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MaildirDoesNotGiveAMessageWithoutDatesAReceivedTime(bool manifest) {
        string root = CreateRoot();
        try {
            string source = Path.Combine(root, "source"), destination = Path.Combine(root, "out");
            Directory.CreateDirectory(source);
            File.WriteAllText(Path.Combine(source, "undated.eml"), "Subject: Undated\r\n\r\nBody");
            File.WriteAllText(Path.Combine(source, "dated.eml"), "Subject: Dated\r\nDate: Mon, 5 Jan 2026 09:30:00 +0000\r\n\r\nBody");
            using EmailStoreSession session = EmailStoreSession.Open(source);

            EmailStoreExportReport report = session.SaveAsMailDirectory(destination, new EmailStoreNativeDirectoryExportOptions {
                Format = EmailStoreNativeDirectoryFormat.Maildir, LossPolicy = OfficeLossPolicy.Fail,
                Output = { WriteManifest = manifest }
            });

            using EmailStoreSession reopened = EmailStoreSession.Open(destination);
            Dictionary<string, EmailDocument> messages = ReadAll(reopened);
            Assert.Null(messages["Undated"].ReceivedDate);
            // Other programs sort by the file time, so without a manifest the message date is read back, and the report says so.
            Assert.Equal(manifest ? null : FirstDate, messages["Dated"].ReceivedDate);
            Assert.Equal(manifest ? 0 : 1, report.Entries.SelectMany(entry => entry.Diagnostics).Count(diagnostic =>
                diagnostic.Code == "EMAIL_STORE_MAILDIR_RECEIVED_TIME_FROM_DATE"));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void AFolderNameTooLongForTheManifestIsReportedAndDoesNotHideOtherFolders() {
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst"), destination = Path.Combine(root, "out");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                writer.AddFolder(new string('\\', 33_000) + "X");
                writer.AddFolder("After: long");
                writer.Complete();
            }

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(pst, destination, EmailStoreMailboxFormat.Maildir,
                options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report });

            Assert.Single(report.NativeDiagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_EXPORT_FOLDER_NOT_IN_MANIFEST");
            using (EmailStoreSession reopened = EmailStoreSession.Open(destination)) {
                Assert.Empty(reopened.Diagnostics);
                Assert.Single(reopened.Folders, folder => folder.Name == "After: long");
            }

            string manifest = Path.Combine(destination, "officeimo-email-store-folders.tsv");
            List<string> rows = File.ReadAllLines(manifest).ToList();
            rows.Insert(1, new string('x', 200_000));
            File.WriteAllLines(manifest, rows);
            using EmailStoreSession damaged = EmailStoreSession.Open(destination);
            Assert.Single(damaged.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_FOLDER_MANIFEST_UNREADABLE");
            Assert.Single(damaged.Folders, folder => folder.Name == "After: long");

            // The end of a header that is too long can look like a whole one.
            rows.RemoveAt(1);
            rows[0] = new string('x', 64 * 1024) + rows[0];
            File.WriteAllLines(manifest, rows);
            using EmailStoreSession badHeader = EmailStoreSession.Open(destination);
            Assert.Single(badHeader.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_FOLDER_MANIFEST_UNREADABLE");
            Assert.DoesNotContain(badHeader.Folders, folder => folder.Name == "After: long");
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MaildirKeepsReceivedTimes(bool manifest) {
        string root = CreateRoot();
        try {
            string pst = Path.Combine(root, "source.pst");
            DateTimeOffset received = FirstDate.AddMinutes(5);
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(pst)) {
                EmailStoreFolderId inbox = writer.AddFolder("Inbox");
                EmailDocument delivered = Message("Delivered", FirstDate, read: true, flagged: false);
                delivered.ReceivedDate = received;
                writer.AddItem(inbox, delivered);
                writer.Complete();
            }
            string destination = Path.Combine(root, "out");
            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(pst, destination,
                EmailStoreMailboxFormat.Maildir, options: new EmailStoreMailboxConversionOptions {
                    LossPolicy = OfficeLossPolicy.Report, WriteMaildirManifest = manifest
                });

            Assert.DoesNotContain(report.Folders.SelectMany(folder => folder.Diagnostics), diagnostic =>
                diagnostic.Code.StartsWith("EMAIL_STORE_EXPORT_RECEIVED_TIME", StringComparison.Ordinal));
            string message = Assert.Single(Directory.GetFiles(destination, "*.officeimo*", SearchOption.AllDirectories));
            Assert.InRange(File.GetLastWriteTimeUtc(message), received.UtcDateTime.AddSeconds(-2), received.UtcDateTime.AddSeconds(2));
            // Tools that copy files often give them a new time. The manifest still knows the original one.
            if (manifest) File.SetLastWriteTimeUtc(message, FirstDate.UtcDateTime.AddYears(1));
            using EmailStoreSession reopened = EmailStoreSession.Open(destination);
            Assert.Equal(received, ReadAll(reopened)["Delivered"].ReceivedDate);
            Assert.Equal(received, Assert.Single(reopened.Search(new EmailStoreQuery()).Results).Summary.ReceivedAt);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    // An IMAP server keeps the received time as the file time, also for a message that was added later.
    [InlineData("1767700000.M1P1.host", "", -3600, -3600)]
    // A copy without file times is newer than the delivery time in the name.
    [InlineData("1767700000.M1P1.host", "", 86400, 0)]
    // The last server's own record in the message wins.
    [InlineData("1767700000.M1P1.host", "Received: from a by b; Tue, 06 Jan 2026 10:00:00 +0000\r\n", 86400, -6400)]
    [InlineData("message", "", 60, 60)]
    public void MaildirOfAnotherProgramHasReceivedTimes(string name, string header, int fileTimeOffset, int expectedOffset) {
        DateTimeOffset delivered = DateTimeOffset.FromUnixTimeSeconds(1767700000);
        string root = CreateRoot();
        try {
            foreach (string directory in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(root, "Inbox", directory));
            string path = Path.Combine(root, "Inbox", "new", name);
            File.WriteAllText(path, header + "Subject: Other\r\n\r\nBody");
            File.SetLastWriteTimeUtc(path, delivered.UtcDateTime.AddSeconds(fileTimeOffset));

            using EmailStoreSession session = EmailStoreSession.Open(root);

            Assert.Equal(delivered.AddSeconds(expectedOffset), ReadAll(session)["Other"].ReceivedDate);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData("new", true)]
    [InlineData("cur", false)]
    public void MaildirWithoutNameSuffixesReadsItsStateFromTheExportManifest(string directory, bool restored) {
        string root = CreateRoot();
        try {
            foreach (string name in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(root, "Inbox", name));
            const string message = "item.0123.officeimo";
            File.WriteAllText(Path.Combine(root, "Inbox", directory, message), "Subject: Kept\r\n\r\nBody");
            // The layout Windows gets: backslashes in the path, and the flags only in their own column.
            File.WriteAllText(Path.Combine(root, "officeimo-email-store-export.tsv"),
                "ItemId\tFolderId\tAssociated\tRecovered\tSucceeded\tBytes\tRelativePath\tMaildirFlags\tDiagnosticCount\tReceivedAtUtc\r\n" +
                // Rows of messages that were deleted since do not matter.
                string.Concat(Enumerable.Repeat("0\tinbox\tfalse\tfalse\ttrue\t20\tInbox\\new\\gone.officeimo\tS\t0\t\r\n", 2_000)) +
                "1\tinbox\tfalse\tfalse\ttrue\t20\tInbox\\new\\" + message + "\tFRS\t0\t\r\n");

            using EmailStoreSession session = EmailStoreSession.Open(root);
            EmailDocument document = ReadAll(session)["Kept"];

            // Another program moves a message to cur when it takes it over, and its own state counts from then on.
            Assert.Equal(restored, document.MessageMetadata.IsRead == true);
            Assert.Equal(restored, document.Properties.TryGetValue("Emlx:Flag:Answered", out object? answered) && answered is true);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void OversizedManifestRowIsReportedAndKeepsTheMessagesReadable() {
        string root = CreateRoot();
        try {
            foreach (string name in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(root, "Inbox", name));
            File.WriteAllText(Path.Combine(root, "Inbox", "new", "item.0123.officeimo"), "Subject: Kept\r\n\r\nBody");
            File.WriteAllText(Path.Combine(root, "officeimo-email-store-export.tsv"),
                "RelativePath\tMaildirFlags\n" + new string('x', 70_000) + "\tS\n");

            using EmailStoreSession session = EmailStoreSession.Open(root);

            Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_MAILDIR_MANIFEST_UNREADABLE");
            Assert.True(ReadAll(session).ContainsKey("Kept"));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void MaildirConversionSkipsSearchFolderReferences() {
        string root = CreateRoot();
        try {
            using EmailStoreSession session = CreateSession(new SearchFolderBackend());
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report = session.ConvertMailbox(destination, EmailStoreMailboxFormat.Maildir);

            AssertCommitted(report);
            Assert.Equal(1, report.SucceededCount);
            Assert.DoesNotContain(report.Folders, folder => folder.SourceFolderId.Value == "search-folder");
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void PstConversionDoesNotCountSearchFolderCopiesAsLoss() {
        string root = CreateRoot();
        try {
            using EmailStoreSession session = CreateSession(new SearchFolderBackend());

            EmailStorePstConversionReport report = session.SaveAsPst(Path.Combine(root, "out.pst"));

            Assert.Equal(2, report.InspectedItems);
            Assert.Equal(1, report.ConvertedItems);
            Assert.Equal(0, report.SkippedItems);
            Assert.False(report.HasLoss);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void SkippedSearchReferencesDoNotHideMaildirTruncation() {
        string root = CreateRoot();
        try {
            using EmailStoreSession session = CreateSession(new SearchFolderBackend(searchFirst: true));
            string destination = Path.Combine(root, "out");

            EmailStoreMailboxConversionReport report = session.ConvertMailbox(destination, EmailStoreMailboxFormat.Maildir,
                options: new EmailStoreMailboxConversionOptions { LossPolicy = OfficeLossPolicy.Report, MaxItems = 1 });

            Assert.Equal(1, report.SucceededCount);
            Assert.True(report.WasTruncated);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private static EmailStoreSession CreateSession(IEmailStoreSessionBackend backend) {
        System.Reflection.ConstructorInfo? constructor = typeof(EmailStoreSession).GetConstructor(
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic, binder: null,
            new[] { typeof(Stream), typeof(bool), typeof(long), typeof(EmailStoreReaderOptions), typeof(IEmailStoreSessionBackend) },
            modifiers: null);
        Assert.NotNull(constructor);
        return (EmailStoreSession)constructor!.Invoke(new object[] { Stream.Null, true, 0L, EmailStoreReaderOptions.Defaults, backend });
    }

    /// <summary>
    /// Mirrors a PST whose search folder lists a message stored in Inbox: reading it through the search folder fails,
    /// as the PST reader does for a reference whose physical parent differs.
    /// </summary>
    private sealed class SearchFolderBackend : IEmailStoreSessionBackend {
        private readonly EmailDocument _document = Message("Stored in inbox", FirstDate, read: true, flagged: false);
        private readonly EmailStoreItemReference[] _references;

        internal SearchFolderBackend(bool searchFirst = false) {
            var search = new EmailStoreItemReference("search", "search-folder", false, false, new EmailStoreItemSummary(_document, false, false));
            var normal = new EmailStoreItemReference("normal", "inbox", false, false, new EmailStoreItemSummary(_document, false, false));
            _references = searchFirst
                ? new[] { search, normal, new EmailStoreItemReference("second", "inbox", false, false, new EmailStoreItemSummary(_document, false, false)) }
                : new[] { normal, search };
            Folders = new[] {
                new EmailStoreFolderInfo("inbox", null, "Inbox", itemCount: searchFirst ? 2 : 1),
                new EmailStoreFolderInfo("search-folder", null, "Search Folder", itemCount: 1, isSearchFolder: true)
            };
        }

        public EmailStoreFormat Format => EmailStoreFormat.Pst;
        public string? DisplayName => "Search folder conversion";
        public long SourceLength => 0;
        public IReadOnlyList<EmailStoreFolderInfo> Folders { get; }
        public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => Array.Empty<EmailStoreDiagnostic>();

        public IEnumerable<EmailStoreItemReference> EnumerateItems(EmailStoreEnumerationOptions options,
            CancellationToken cancellationToken) =>
            (options.FolderId == null ? _references : _references.Where(reference => reference.FolderId.Value == options.FolderId?.Value))
                .Take(options.MaxItems);

        public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference, CancellationToken cancellationToken) =>
            reference.Summary!;

        public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
            CancellationToken cancellationToken) {
            if (reference.FolderId.Value == "search-folder") throw new KeyNotFoundException("The referenced node is not in this folder.");
            return new EmailStoreItem(reference.Id.Value, reference.FolderId.Value, _document, loadedParts: options.Parts,
                format: Format, summary: reference.Summary);
        }

        public void Dispose() { }
    }

    private static int CountOccurrences(string text, string value) {
        int count = 0;
        for (int index = text.IndexOf(value, StringComparison.Ordinal); index >= 0;
             index = text.IndexOf(value, index + value.Length, StringComparison.Ordinal)) {
            if (index == 0 || text[index - 1] == '\n') count++;
        }
        return count;
    }

    /// <summary>Converts, and returns the report that the refusal of a conversion with loss carries.</summary>
    private static EmailStoreMailboxConversionReport Convert(string source, string destination, EmailStoreMailboxFormat format,
        EmailStoreMailboxConversionOptions options) {
        if (options.LossPolicy == OfficeLossPolicy.Report) return EmailStoreConverter.ConvertMailbox(source, destination, format, options: options);
        var refused = Assert.Throws<OfficeConversionException>(() => EmailStoreConverter.ConvertMailbox(source, destination, format, options: options));
        return Assert.IsType<EmailStoreMailboxConversionReport>(refused.Report);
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
        var byId = session.Folders.ToDictionary(folder => folder.Id.Value, StringComparer.Ordinal);
        var parts = new List<string>();
        for (string? current = folderId; current != null && byId.TryGetValue(current, out EmailStoreFolderInfo? folder);
             current = folder.ParentId?.Value) {
            parts.Insert(0, folder.Name);
        }
        return string.Join("/", parts);
    }

    private static EmailDocument Message(string subject, DateTimeOffset date, bool read, bool flagged) {
        var document = EmailDocument.Create()
            .Subject(subject)
            .Date(date)
            .From(new EmailAddress("sender@example.com", "Sender"));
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

    private sealed class CountingReadStream : MemoryStream {
        internal CountingReadStream(byte[] bytes) : base(bytes, writable: false) { }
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
