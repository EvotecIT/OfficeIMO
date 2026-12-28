using System.Security.Cryptography;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreThunderbirdMigrationTests {
    private const string ManifestName = "officeimo-mailbox-manifest.tsv";
    private const string MailboxName = "Migration Mail";
    private const string EmptyFolderName = "Empty Folder";
    private const string UncommittedTail = "uncommitted data after the durable checkpoint\n";
    private static readonly byte[] AttachmentBytes = { 0, 1, 23, 128, 255 };

    [Fact]
    public void ResumeRetainsCommittedBytesAndDiscardsUncommittedMailboxAndManifestTails() {
        using var fixture = new MailboxFixture();
        byte[] sourceBytes = File.ReadAllBytes(fixture.Source);
        string stagedBundle = InterruptAfterFirstMessage(fixture);
        AssertOwnerOnlyDirectory(Path.GetDirectoryName(stagedBundle)!);
        AssertOwnerOnlyDirectory(stagedBundle);
        string mailbox = FindMailbox(stagedBundle);
        string manifest = Path.Combine(stagedBundle, ManifestName);
        byte[] committedMailbox = File.ReadAllBytes(mailbox);
        Assert.Equal("First", Assert.Single(new EmailMailboxReader().ReadEntries(mailbox)).Entry.Document.Subject);
        File.AppendAllText(mailbox, UncommittedTail, Encoding.ASCII);
        File.AppendAllText(manifest, UncommittedTail, Encoding.ASCII);

        EmailStoreThunderbirdMigrationReport report = Resume(fixture);

        Assert.True(report.WasResumed);
        AssertCommittedAndVerified(report);
        Assert.False(Directory.Exists(report.CheckpointDirectory));
        AssertOwnerOnlyDirectory(fixture.Destination);
        string published = FindMailbox(fixture.Destination);
        byte[] publishedBytes = File.ReadAllBytes(published);
        Assert.Equal(committedMailbox, publishedBytes.Take(committedMailbox.Length).ToArray());
        Assert.DoesNotContain(UncommittedTail, Encoding.ASCII.GetString(publishedBytes), StringComparison.Ordinal);
        Assert.DoesNotContain(UncommittedTail, File.ReadAllText(Path.Combine(fixture.Destination, ManifestName)),
            StringComparison.Ordinal);
        Assert.Equal(0L, new FileInfo(Path.Combine(published + ".sbd", EmptyFolderName)).Length);

        EmailDocument[] reopened = new EmailMailboxReader(new EmailMailboxLoadOptions { MboxVariant = MboxVariant.Mboxrd })
            .ReadEntries(published).Select(entry => entry.Entry.Document).ToArray();
        Assert.Equal(new[] { "First", "Second" }, reopened.Select(document => document.Subject));
        string firstStatus = Assert.Single(reopened[0].Headers, header =>
            header.Name.Equals("X-Mozilla-Status", StringComparison.OrdinalIgnoreCase)).Value;
        Assert.Equal("0005", firstStatus);
        Assert.Equal("1000", Assert.Single(reopened[1].Headers, header => header.Name == "X-Mozilla-Status").Value);
        string firstBody = Assert.IsType<string>(reopened[0].Body.Text).Replace("\r\n", "\n");
        Assert.Contains("\nFrom a body line\n>From an already quoted body line\n", firstBody, StringComparison.Ordinal);
        EmailAttachment attachment = Assert.Single(reopened[0].Attachments);
        Assert.Equal("payload.bin", attachment.FileName);
        Assert.Equal(AttachmentBytes, attachment.Content);
        Assert.Empty(reopened[1].Attachments);

        EmailStoreThunderbirdMigrationVerification verification = EmailStore.VerifyThunderbirdMigration(fixture.Destination);
        Assert.True(verification.IsSuccessful);
        Assert.Equal(2, verification.ItemCount);
        Assert.Equal(1, verification.AttachmentCount);
        Assert.Equal(sourceBytes, File.ReadAllBytes(fixture.Source));
    }

    [Fact]
    public void ResumeRejectsAChangedSourceOfTheSameLengthEvenWhenItsItemsStillOpen() {
        using var fixture = new MailboxFixture();
        long offset = new FileInfo(fixture.Source).Length;
        WriteByte(fixture.Source, offset, 0x11);
        string stagedBundle = InterruptAfterFirstMessage(fixture);
        string mailbox = FindMailbox(stagedBundle);
        byte[] committedMailbox = File.ReadAllBytes(mailbox);
        WriteByte(fixture.Source, offset, 0x22);
        Assert.Equal(offset + 1, new FileInfo(fixture.Source).Length);
        using (EmailStore changed = EmailStore.Open(fixture.Source)) {
            Assert.Equal(2, changed.EnumerateItems().Count());
        }

        Assert.Throws<InvalidDataException>(() => Resume(fixture));

        Assert.Equal(committedMailbox, File.ReadAllBytes(mailbox));
        Assert.False(Directory.Exists(fixture.Destination));
        WriteByte(fixture.Source, offset, 0x11);
        AssertCommittedAndVerified(Resume(fixture));
    }

    [Fact]
    public void ResumeDoesNotTruncateAStageWhoseCommittedMessageChanged() {
        using var fixture = new MailboxFixture();
        string stagedBundle = InterruptAfterFirstMessage(fixture);
        string mailbox = FindMailbox(stagedBundle);
        string manifest = Path.Combine(stagedBundle, ManifestName);
        SetReadFlagToUnread(mailbox);
        File.AppendAllText(mailbox, UncommittedTail, Encoding.ASCII);
        File.AppendAllText(manifest, UncommittedTail, Encoding.ASCII);
        byte[] modifiedMailbox = File.ReadAllBytes(mailbox);
        byte[] modifiedManifest = File.ReadAllBytes(manifest);

        Assert.Throws<InvalidDataException>(() => Resume(fixture));

        Assert.False(Directory.Exists(fixture.Destination));
        Assert.Equal(modifiedMailbox, File.ReadAllBytes(mailbox));
        Assert.Equal(modifiedManifest, File.ReadAllBytes(manifest));
    }

    [Fact]
    public void ResumeRejectsAZeroItemFolderCursorThatDisagreesWithTheJournalBeforeTruncatingAnyTail() {
        using var fixture = new MailboxFixture();
        EmailStoreThunderbirdMigrationPlan plan = EmailStore.PlanThunderbirdMigration(fixture.Source, fixture.Destination);
        Assert.True(plan.CanMigrate);
        using var cancellation = new CancellationTokenSource();
        int? inspectedAtInterruption = null;
        var progress = new InlineProgress(status => {
            inspectedAtInterruption = status.CompletedCount;
            cancellation.Cancel();
        });
        Assert.ThrowsAny<OperationCanceledException>(() => EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, Options(progress: progress), cancellation.Token));
        Assert.Equal(0, inspectedAtInterruption);

        string checkpoint = Path.Combine(plan.CheckpointDirectory, "checkpoint.bin");
        byte[] validCheckpoint = File.ReadAllBytes(checkpoint);
        using (var stream = new FileStream(checkpoint, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        using (var reader = new BinaryReader(stream, Encoding.UTF8, leaveOpen: true))
        using (var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
            _ = reader.ReadInt32(); // The persisted schema version precedes the folder cursor.
            int currentFolder = reader.ReadInt32();
            Assert.InRange(currentFolder, 1, plan.FolderCount - 2);
            Assert.Equal(0, reader.ReadInt32());
            stream.Position = sizeof(int);
            writer.Write(currentFolder + 1);
        }
        string manifest = Path.Combine(plan.CheckpointDirectory, "bundle", ManifestName);
        File.AppendAllText(manifest, UncommittedTail, Encoding.ASCII);
        byte[] journalWithTail = File.ReadAllBytes(manifest);

        Assert.Throws<InvalidDataException>(() => Resume(fixture));

        Assert.Equal(journalWithTail, File.ReadAllBytes(manifest));
        Assert.False(Directory.Exists(fixture.Destination));
        File.WriteAllBytes(checkpoint, validCheckpoint);
        AssertCommittedAndVerified(Resume(fixture));
    }

    [Fact]
    public void PublishedVerificationRejectsAChangedFlagInAnOtherwiseReadableMessage() {
        using var fixture = new MailboxFixture();
        AssertCommittedAndVerified(EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination,
            Options()));
        string mailbox = FindMailbox(fixture.Destination);
        long originalLength = new FileInfo(mailbox).Length;
        SetReadFlagToUnread(mailbox);
        Assert.Equal(originalLength, new FileInfo(mailbox).Length);
        Assert.Equal(2, new EmailMailboxReader().ReadEntries(mailbox).Count());

        EmailStoreThunderbirdMigrationVerification verification = EmailStore.VerifyThunderbirdMigration(fixture.Destination);

        Assert.False(verification.IsSuccessful);
        Assert.Contains(verification.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_VERIFICATION_FAILED");
    }

    [Theory]
    [InlineData("hidden@example.test", "copied@example.test", false)]
    [InlineData("Body start", "Body shift", true)]
    [InlineData("<p>HTML body</p>", "<p>Otherbody</p>", true)]
    public void PublishedVerificationComparesReadableBodiesAndEnvelopeToSourceEvidence(
        string original, string replacement, bool isBody) {
        using var fixture = new MailboxFixture();
        AssertCommittedAndVerified(EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, Options()));
        string mailbox = FindMailbox(fixture.Destination);
        string manifest = Path.Combine(fixture.Destination, ManifestName);
        string[] rows = File.ReadAllLines(manifest);
        int firstItem = Array.FindIndex(rows, row => row.StartsWith("item\t", StringComparison.Ordinal));
        Assert.True(firstItem >= 0);
        string[] item = rows[firstItem].Split('\t');
        int frameLength = int.Parse(item[3], System.Globalization.CultureInfo.InvariantCulture);

        string archive = File.ReadAllText(mailbox, Encoding.ASCII);
        if (isBody) {
            EmailDocument message = new EmailMailboxReader().ReadEntries(mailbox).First().Entry.Document;
            string body = original.StartsWith("<", StringComparison.Ordinal) ? message.Body.Html! : message.Body.Text!;
            Assert.StartsWith(original, body, StringComparison.Ordinal);
            if (archive.IndexOf(original, StringComparison.Ordinal) < 0) {
                // Thirty ASCII bytes fit on the first base64 line and end at a complete encoding group.
                string prefix = body.Substring(0, Math.Min(30, body.Length));
                replacement = Convert.ToBase64String(Encoding.UTF8.GetBytes(replacement + prefix.Substring(original.Length)));
                original = Convert.ToBase64String(Encoding.UTF8.GetBytes(prefix));
            }
        } else {
            int headerStart = archive.IndexOf("\nBcc: ", StringComparison.Ordinal);
            Assert.InRange(headerStart, 0, frameLength - 1);
            int headerEnd = archive.IndexOf('\n', headerStart + 1);
            string header = archive.Substring(headerStart, headerEnd - headerStart);
            Assert.Contains(original, header, StringComparison.Ordinal);
            replacement = header.Replace(original, replacement);
            original = header;
        }
        int offset = archive.IndexOf(original, StringComparison.Ordinal);
        Assert.InRange(offset, 0, frameLength - original.Length);
        Assert.Equal(original.Length, replacement.Length);
        archive = archive.Substring(0, offset) + replacement + archive.Substring(offset + original.Length);
        File.WriteAllText(mailbox, archive, Encoding.ASCII);
        using (SHA256 sha = SHA256.Create()) {
            byte[] fingerprint = sha.ComputeHash(Encoding.ASCII.GetBytes(archive.Substring(0, frameLength)));
            item[4] = BitConverter.ToString(fingerprint).Replace("-", string.Empty).ToLowerInvariant();
        }
        rows[firstItem] = string.Join("\t", item);
        File.WriteAllText(manifest, string.Join("\n", rows) + "\n", new UTF8Encoding(false));
        EmailMailboxEntryReadResult[] reopened = new EmailMailboxReader().ReadEntries(mailbox).ToArray();
        Assert.Equal(2, reopened.Length);
        if (!isBody) Assert.Contains(reopened[0].Entry.Document.Recipients, recipient =>
            recipient.Kind == EmailRecipientKind.Bcc && recipient.Address.Address == "copied@example.test");

        EmailStoreThunderbirdMigrationVerification verification = EmailStore.VerifyThunderbirdMigration(fixture.Destination);

        Assert.False(verification.IsSuccessful);
        Assert.Contains(verification.Diagnostics, diagnostic => diagnostic.Message.Contains(
            "does not match the source", StringComparison.Ordinal));
    }

    [Fact]
    public void TaskProjectionDoesNotReplaceTheVerifiedMessageEnvelope() {
        using var fixture = new MailboxFixture(withTask: true);

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, Options());

        AssertCommittedAndVerified(report);
        EmailDocument task = new EmailMailboxReader().ReadEntries(FindMailbox(fixture.Destination)).Last().Entry.Document;
        Assert.Equal("owner@example.test", task.From?.Address);
        Assert.DoesNotContain(task.Headers, header => header.Name.Equals("From", StringComparison.OrdinalIgnoreCase));
        Assert.Equal("Second body", task.Body.Text);
        Assert.Equal("utf-8", task.Body.TextCharset);
    }

    [Fact]
    public void ManifestRetainsNativeDeliveryTimeWithoutInventingAReceivedHeader() {
        var delivered = new DateTimeOffset(2026, 12, 1, 10, 4, 25, TimeSpan.Zero).AddTicks(1234567);
        using var fixture = new MailboxFixture(configureFirst: message => message.ReceivedDate = delivered);

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, Options());

        AssertCommittedAndVerified(report);
        string manifest = Path.Combine(fixture.Destination, ManifestName);
        string row = File.ReadLines(manifest)
            .First(line => line.StartsWith("item\t", StringComparison.Ordinal));
        Assert.EndsWith("\t2026-12-01T10:04:25.1234567+00:00", row, StringComparison.Ordinal);
        EmailDocument reopened = new EmailMailboxReader().ReadEntries(FindMailbox(fixture.Destination)).First().Entry.Document;
        Assert.Null(reopened.ReceivedDate);

        string journal = File.ReadAllText(manifest);
        File.WriteAllText(manifest, journal.Replace("10:04:25.1234567+00:00", "10:14:25.1234567+00:00"));
        Assert.False(EmailStore.VerifyThunderbirdMigration(fixture.Destination).IsSuccessful);
    }

    [Fact]
    public void WarnPublishesReadableMessagesWhenAnotherExceedsTheMimePartLimit() {
        using var fixture = new MailboxFixture(configureFirst: message => {
            // With the fixture's plain and HTML bodies, 9,999 attachments cross the MIME entity limit.
            for (int index = message.Attachments.Count; index < 9_999; index++) {
                message.AddAttachment(new EmailAttachment {
                    FileName = "payload.bin", ContentType = "application/octet-stream", Content = AttachmentBytes
                });
            }
        });

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, Options());

        Assert.True(report.IsCommitted, string.Join("\n", report.Diagnostics.Select(diagnostic => diagnostic.Message)));
        Assert.True(report.HasLoss);
        Assert.Equal(1, report.ItemsSkipped);
        var limit = Assert.Single(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_WRITE_LIMIT");
        Assert.Contains("MaxParts", limit.Message, StringComparison.Ordinal);
        Assert.Equal("Second", Assert.Single(new EmailMailboxReader().ReadEntries(FindMailbox(fixture.Destination))).Entry.Document.Subject);
        Assert.True(EmailStore.VerifyThunderbirdMigration(fixture.Destination).IsSuccessful);
    }

    [Fact]
    public void MigrationPreservesResolvedRoomAndResourceRecipientsFromPst() {
        using var fixture = new MailboxFixture(configureFirst: message => {
            message.MessageClass = "IPM.Appointment";
            message.OutlookItemKind = OutlookItemKind.Appointment;
            DateTimeOffset start = message.Date!.Value;
            message.Appointment = new OutlookAppointment { Start = start, End = start.AddHours(1) };
            message.AddRecipient(new EmailRecipient(EmailRecipientKind.Room,
                new EmailAddress("room@example.test") { AddressType = "EX" }));
            message.AddRecipient(new EmailRecipient(EmailRecipientKind.Resource,
                new EmailAddress("projector@example.test") { AddressType = "EX" }));
            message.AddRecipient(new EmailRecipient(EmailRecipientKind.Bcc,
                new EmailAddress("private-room@example.test")) { MapiDisplayTypeEx = 7 });
        });

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, Options());

        AssertCommittedAndVerified(report);
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code is
            EmailDiagnosticCodes.NativeAddressUnresolvedForEml or EmailDiagnosticCodes.RecipientRoleNotRepresentedInEml);
        EmailDocument reopened = new EmailMailboxReader().ReadEntries(FindMailbox(fixture.Destination)).First().Entry.Document;
        Assert.Contains(reopened.Recipients, recipient =>
            recipient.Kind == EmailRecipientKind.Room && recipient.Address.Address == "room@example.test");
        Assert.Contains(reopened.Recipients, recipient =>
            recipient.Kind == EmailRecipientKind.Resource && recipient.Address.Address == "projector@example.test");
        Assert.Equal(EmailRecipientKind.Bcc, Assert.Single(reopened.Recipients, recipient =>
            recipient.Address.Address == "private-room@example.test").Kind);
    }

    [Fact]
    public void StrictMigrationDoesNotPublishWhenTheItemBudgetOmitsAMessage() {
        using var fixture = new MailboxFixture();

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, new EmailStoreThunderbirdMigrationOptions { MaxItems = 1 });

        Assert.Equal(1, report.ItemsScanned);
        Assert.True(report.HasLoss);
        Assert.False(report.IsCommitted);
        Assert.False(Directory.Exists(fixture.Destination));
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_ITEM_LIMIT");
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_LOSS_BLOCKED");
    }

    [Fact]
    public void PermissiveMigrationKeepsTheMessageAndReportsUnresolvedNativeAddresses() {
        using var fixture = new MailboxFixture(unresolvedAddresses: true);

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination,
            new EmailStoreThunderbirdMigrationOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.True(report.IsCommitted);
        Assert.True(report.HasLoss);
        Assert.Equal(2, report.ItemsScanned);
        Assert.Equal(2, report.ItemsWritten);
        Assert.Equal(0, report.ItemsSkipped);
        var verification = Assert.IsType<EmailStoreThunderbirdMigrationVerification>(report.Verification);
        Assert.True(verification.IsSuccessful);
        Assert.Equal(2, verification.ItemCount);
        Assert.Equal(2, verification.AttachmentCount);
        EmailDiagnostic[] omissions = report.Diagnostics
            .Where(diagnostic => diagnostic.Code == EmailDiagnosticCodes.NativeAddressUnresolvedForEml).ToArray();
        Assert.True(omissions.Length == 5, string.Join("\n", omissions.Select(omission => omission.Location)));
        Assert.All(omissions, omission => Assert.Equal(OfficeDiagnosticSeverity.Warning, omission.Severity));
        Assert.DoesNotContain(omissions, omission => omission.Location?.EndsWith("/headers/from", StringComparison.Ordinal) == true);
        Assert.Contains(omissions, omission => omission.Location?.EndsWith("/headers/sender", StringComparison.Ordinal) == true);
        Assert.Contains(omissions, omission => omission.Location?.Contains("/recipients/", StringComparison.Ordinal) == true);
        Assert.Contains(omissions, omission => omission.Location?.EndsWith("/headers/disposition-notification-to", StringComparison.Ordinal) == true);
        Assert.Contains(omissions, omission => omission.Location?.EndsWith("/headers/return-receipt-to", StringComparison.Ordinal) == true);
        Assert.Contains(omissions, omission => omission.Location?.EndsWith("/headers/cc", StringComparison.Ordinal) == true);
        string mailbox = FindMailbox(fixture.Destination);
        EmailMailboxEntry second = Assert.Single(new EmailMailboxReader().ReadEntries(mailbox),
            entry => entry.Entry.Document.Subject == "Re: Second").Entry;
        Assert.Equal("recovered@example.test", second.Document.From?.Address);
        Assert.Null(second.Document.Sender);
        Assert.Null(second.Document.MessageMetadata.ReadReceiptDestination);
        Assert.Contains("Doe, John", second.Document.MessageMetadata.DeliveryReceiptDestination);
        Assert.Contains("receipt@example.test", second.Document.MessageMetadata.DeliveryReceiptDestination);
        Assert.Equal("recovered@example.test", second.EnvelopeSender);
        Assert.Equal(new[] { "recipient@example.test", "secondary@example.test" }, second.Document.Recipients
            .Where(recipient => recipient.Kind == EmailRecipientKind.To).Select(recipient => recipient.Address.Address));
        Assert.Equal("copy@example.test", Assert.Single(second.Document.Recipients,
            recipient => recipient.Kind == EmailRecipientKind.Cc).Address.Address);
        Assert.Contains("Second body", second.Document.Body.Text, StringComparison.Ordinal);
        EmailAttachment attachment = Assert.Single(second.Document.Attachments);
        Assert.Equal("kept.bin", attachment.FileName);
        Assert.Equal(AttachmentBytes, attachment.Content);
        Assert.DoesNotContain("/o=Example", File.ReadAllText(mailbox), StringComparison.Ordinal);
        Assert.Contains(EmailDiagnosticCodes.NativeAddressUnresolvedForEml,
            File.ReadAllText(Path.Combine(fixture.Destination, ManifestName)), StringComparison.Ordinal);
    }

    [Fact]
    public void StrictMigrationRejectsUnresolvedNativeAddressesAndLeavesTheDestinationAbsent() {
        using var fixture = new MailboxFixture(unresolvedAddresses: true);
        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination);

        Assert.False(report.IsCommitted);
        Assert.True(report.HasLoss);
        Assert.False(Directory.Exists(fixture.Destination));
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == EmailDiagnosticCodes.NativeAddressUnresolvedForEml);
    }

    [Fact]
    public void PlanReportsThunderbirdFolderRenamesBeforeWritingAndExportKeepsDistinctPortableFolders() {
        string prefix = new string('A', 55);
        using var fixture = new MailboxFixture(additionalFolders: new[] { prefix + " east", prefix + " west" });

        EmailStoreThunderbirdMigrationPlan strict = EmailStore.PlanThunderbirdMigration(fixture.Source, fixture.Destination);
        Assert.False(strict.CanMigrate);
        Assert.Equal(2, strict.Diagnostics.Count(diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_FOLDER_RENAMED"));
        EmailStoreThunderbirdMigrationReport blocked = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination);
        Assert.False(blocked.IsCommitted);
        Assert.True(blocked.HasLoss);
        Assert.Equal(0, blocked.ItemsScanned);
        Assert.False(Directory.Exists(blocked.CheckpointDirectory));
        Assert.False(Directory.Exists(fixture.Destination));

        var options = new EmailStoreThunderbirdMigrationOptions { LossPolicy = OfficeLossPolicy.Report };
        EmailStoreThunderbirdMigrationPlan plan = EmailStore.PlanThunderbirdMigration(fixture.Source, fixture.Destination, options);
        Assert.True(plan.CanMigrate);
        Assert.Equal(new[] { OfficeDiagnosticSeverity.Warning, OfficeDiagnosticSeverity.Warning }, plan.Diagnostics
            .Where(diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_FOLDER_RENAMED")
            .Select(diagnostic => diagnostic.Severity));
        EmailStoreThunderbirdMigrationReport accepted = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, options);
        AssertCommittedAndVerified(accepted);
        Assert.True(accepted.HasLoss);
        string[] names = Directory.EnumerateFiles(Path.Combine(fixture.Destination, "Local Folders"), "A*", SearchOption.AllDirectories)
            .Select(static path => Path.GetFileName(path)!).OrderBy(static name => name, StringComparer.Ordinal).ToArray();
        Assert.Equal(new[] { new string('A', 53) + "-2", prefix }, names);
        string manifest = Path.Combine(fixture.Destination, ManifestName);
        Assert.Equal(2, File.ReadLines(manifest).Count(line =>
            line.StartsWith("note\t", StringComparison.Ordinal) &&
            line.Contains("\tEMAIL_STORE_MAILBOX_MIGRATION_FOLDER_RENAMED\t1", StringComparison.Ordinal)));
    }

    [Fact]
    public void StrictResumeRetainsSourceContentLossRecordedAtAnInterruptedCheckpoint() {
        using var fixture = new MailboxFixture(partialMessage: true);
        using (EmailStore source = EmailStore.Open(fixture.Source)) {
            EmailStoreItemReference first = source.EnumerateItems().First();
            Assert.True(source.ReadItem(first).ContentAvailability.IsPotentiallyPartial);
        }
        using var cancellation = new CancellationTokenSource();
        var progress = new InlineProgress(status => {
            if (status.CompletedCount == 1) cancellation.Cancel();
        });
        Assert.ThrowsAny<OperationCanceledException>(() => EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, new EmailStoreThunderbirdMigrationOptions { CheckpointInterval = 1, Progress = progress }, cancellation.Token));

        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, new EmailStoreThunderbirdMigrationOptions { Resume = true, CheckpointInterval = 1 });

        Assert.True(report.WasResumed);
        Assert.True(report.HasLoss);
        Assert.False(report.IsCommitted);
        Assert.False(Directory.Exists(fixture.Destination));
        Assert.Contains("EMAIL_STORE_MAILBOX_MIGRATION_PARTIAL_MESSAGE",
            File.ReadAllText(Path.Combine(report.CheckpointDirectory, "bundle", ManifestName)), StringComparison.Ordinal);
    }

    [Fact]
    public void ResumeAppliesASmallerOutputLimitToTheMailboxesItKeeps() {
        using var fixture = new MailboxFixture();
        string checkpoint = EmailStore.PlanThunderbirdMigration(fixture.Source, fixture.Destination).CheckpointDirectory;
        using var cancellation = new CancellationTokenSource();
        // The report after the second message leaves nothing for the resumed run to write.
        var progress = new InlineProgress(status => {
            if (status.CompletedCount == 2) cancellation.Cancel();
        });
        Assert.ThrowsAny<OperationCanceledException>(() => EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, Options(progress: progress), cancellation.Token));
        long written = new FileInfo(FindMailbox(Path.Combine(checkpoint, "bundle"))).Length;
        EmailStoreThunderbirdMigrationOptions smaller = Options(resume: true);
        smaller.MaxOutputBytes = written - 1;

        var failure = Assert.Throws<OfficeLimitExceededException>(() =>
            EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, smaller));

        Assert.Equal(nameof(EmailStoreThunderbirdMigrationOptions.MaxOutputBytes), failure.LimitName);
        Assert.False(Directory.Exists(fixture.Destination));
        AssertCommittedAndVerified(Resume(fixture));
    }

    private static EmailStoreThunderbirdMigrationOptions Options(bool resume = false, IProgress<OfficeProgress>? progress = null) =>
        new EmailStoreThunderbirdMigrationOptions { LossPolicy = OfficeLossPolicy.Report, Resume = resume, CheckpointInterval = 1, Progress = progress };

    private static EmailStoreThunderbirdMigrationReport Resume(MailboxFixture fixture) =>
        EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, Options(resume: true));

    private static string InterruptAfterFirstMessage(MailboxFixture fixture) {
        EmailStoreThunderbirdMigrationPlan plan = EmailStore.PlanThunderbirdMigration(fixture.Source, fixture.Destination);
        Assert.True(plan.CanMigrate);
        Assert.False(Directory.Exists(plan.CheckpointDirectory));
        using var cancellation = new CancellationTokenSource();
        int writtenAtInterruption = 0;
        var progress = new InlineProgress(status => {
            if (status.CompletedCount <= 0) return;
            writtenAtInterruption = status.CompletedCount;
            cancellation.Cancel();
        });
        Assert.ThrowsAny<OperationCanceledException>(() => EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, Options(progress: progress), cancellation.Token));
        Assert.Equal(1, writtenAtInterruption);
        Assert.False(Directory.Exists(fixture.Destination));
        return Path.Combine(plan.CheckpointDirectory, "bundle");
    }

    private static void AssertCommittedAndVerified(EmailStoreThunderbirdMigrationReport report) {
        string diagnostics = string.Join(Environment.NewLine,
            report.Diagnostics.Select(diagnostic => diagnostic.Code + " " + diagnostic.Message));
        Assert.True(report.IsCommitted, diagnostics);
        Assert.Equal(2, report.ItemsScanned);
        Assert.Equal(2, report.ItemsWritten);
        Assert.Equal(0, report.ItemsSkipped);
        var verification = Assert.IsType<EmailStoreThunderbirdMigrationVerification>(report.Verification);
        Assert.True(verification.IsSuccessful);
        Assert.Equal(2, verification.ItemCount);
        Assert.Equal(1, verification.AttachmentCount);
    }

    private static string FindMailbox(string bundle) => Assert.Single(
        Directory.EnumerateFiles(Path.Combine(bundle, "Local Folders"), "*", SearchOption.AllDirectories),
        path => Path.GetFileName(path) == MailboxName);

    private static void SetReadFlagToUnread(string mailbox) {
        const string startingStatus = "X-Mozilla-Status: 0005";
        int firstStatus = File.ReadAllText(mailbox, Encoding.ASCII).IndexOf(startingStatus, StringComparison.Ordinal);
        Assert.True(firstStatus >= 0);
        WriteByte(mailbox, firstStatus + startingStatus.Length - 1, (byte)'4');
    }

    private static void WriteByte(string path, long offset, byte value) {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.None);
        stream.Position = offset;
        stream.WriteByte(value);
    }

    private static void AssertOwnerOnlyDirectory(string directory) {
#if NET8_0_OR_GREATER
        if (OperatingSystem.IsLinux() || OperatingSystem.IsMacOS() || OperatingSystem.IsFreeBSD()) {
            const UnixFileMode ownerAccess = UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute;
            const UnixFileMode otherAccess = UnixFileMode.GroupRead | UnixFileMode.GroupWrite | UnixFileMode.GroupExecute |
                UnixFileMode.OtherRead | UnixFileMode.OtherWrite | UnixFileMode.OtherExecute;
            Assert.Equal(ownerAccess, File.GetUnixFileMode(directory) & (ownerAccess | otherAccess));
        }
#endif
    }

    internal sealed class InlineProgress : IProgress<OfficeProgress> {
        private readonly Action<OfficeProgress> _onProgress;

        internal InlineProgress(Action<OfficeProgress> onProgress) => _onProgress = onProgress;

        public void Report(OfficeProgress value) => _onProgress(value);
    }

    private sealed class MailboxFixture : IDisposable {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-verified-mailbox-" + Guid.NewGuid().ToString("N"));

        internal MailboxFixture(bool partialMessage = false, IReadOnlyList<string>? additionalFolders = null,
            bool unresolvedAddresses = false, bool withTask = false, Action<EmailDocument>? configureFirst = null) {
            Directory.CreateDirectory(_root);
            Source = Path.Combine(_root, "source.pst");
            Destination = Path.Combine(_root, "destination");
            try {
                WriteArchive(Source, partialMessage, additionalFolders ?? Array.Empty<string>(), unresolvedAddresses,
                    withTask, configureFirst);
            } catch {
                Dispose();
                throw;
            }
        }

        internal string Source { get; }
        internal string Destination { get; }

        public void Dispose() => Directory.Delete(_root, recursive: true);

        private static void WriteArchive(string path, bool partialMessage, IReadOnlyList<string> additionalFolders,
            bool unresolvedAddresses, bool withTask, Action<EmailDocument>? configureFirst) {
            using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
            EmailStoreFolderId folder = writer.AddFolder(MailboxName);
            writer.AddFolder(EmptyFolderName, folder);
            foreach (string name in additionalFolders) writer.AddFolder(name);

            EmailDocument first = CreateMessage("First");
            first.Body.Text = "Body start\r\nFrom a body line\r\n>From an already quoted body line\r\nBody end";
            first.Body.Html = "<p>HTML body</p>";
            first.AddRecipient(new EmailRecipient(EmailRecipientKind.Bcc, new EmailAddress("hidden@example.test")));
            first.MessageMetadata.IsRead = true;
            first.MessageMetadata.FollowUp.Status = OutlookFollowUpStatus.Flagged;
            if (partialMessage) first.MapiWritePatch.Set(MapiKnownProperties.PidTag.MessageStatus, 0x1000);
            first.AddAttachment(new EmailAttachment {
                FileName = "payload.bin", ContentType = "application/octet-stream",
                Content = AttachmentBytes, Length = AttachmentBytes.Length
            });
            configureFirst?.Invoke(first);
            writer.AddItem(folder, first);

            EmailDocument second = CreateMessage("Second");
            second.MessageMetadata.IsRead = false;
            second.AddMapiProperty(new MapiProperty(0x1081, MapiPropertyType.Integer32, 104));
            if (withTask) {
                second.MessageClass = "IPM.Task";
                second.OutlookItemKind = OutlookItemKind.Task;
                second.From = null;
                second.Task = new OutlookTask { Owner = "owner@example.test" };
            }
            if (unresolvedAddresses) {
                second.MapiWritePatch.Set(MapiKnownProperties.PidTag.Subject, "\u0001\u0005Re: Second");
                second.From = new EmailAddress("/o=Example/ou=Recipients/cn=Sender") { AddressType = "EX" };
                second.AddRecipient(new EmailRecipient(EmailRecipientKind.To,
                    new EmailAddress("/o=Example/ou=Recipients/cn=Employee") { AddressType = "SMTP" }));
                second.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("recipient@example.test")));
                second.MessageMetadata.ReadReceiptRequested = true;
                second.MapiWritePatch.Set(MapiKnownProperties.PidTag.TransportMessageHeaders,
                    "From: recovered@example.test\r\nTo: recipient@example.test, secondary@example.test\r\n" +
                    "Cc: copy@example.test, Broken <\r\n" +
                    "Return-Receipt-To: =?UTF-8?B?RG9lLCBKb2hu?= <receipt@example.test>, Broken <");
                second.AddAttachment(new EmailAttachment {
                    FileName = "kept.bin", ContentType = "application/octet-stream",
                    Content = AttachmentBytes, Length = AttachmentBytes.Length
                });
            }
            writer.AddItem(folder, second);
            writer.Complete();
        }

        private static EmailDocument CreateMessage(string subject) {
            var message = EmailDocument.Create()
                .Subject(subject)
                .MessageClass("IPM.Note")
                .From(new EmailAddress("sender@example.test", "Migration Sender"))
                .Date(new DateTimeOffset(2026, 12, 1, 10, 0, 0, TimeSpan.Zero))
                .MessageId(subject + "@example.test");
            message.Body.Text = subject + " body";
            return message;
        }
    }
}
