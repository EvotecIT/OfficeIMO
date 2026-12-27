using OfficeIMO.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreThunderbirdMigrationRecoveryTests {
    private const uint RootNid = 0x122;
    private const uint InboxNid = 0x602;
    private const uint ArchiveNid = 0x622;
    private const uint InboxMessageNid = 0x604;
    private const uint ArchiveMessageNid = 0x624;
    private const string Duplicate = "EMAIL_STORE_MAILBOX_MIGRATION_DUPLICATE_ITEM";

    [Fact]
    public void MigrationTreatsNegativeFolderCountAsUnknown() {
        using var fixture = new Fixture(negativeInboxCount: true);

        EmailStoreThunderbirdMigrationReport result = Migrate(fixture);

        AssertPublished(result);
        Assert.Equal(0, result.SkippedItems);
        Assert.DoesNotContain(result.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_FOLDER_COUNT");
    }

    [Fact]
    public void WarnSkipsACrossFolderReferenceAndStillPublishesValidMessages() {
        using var fixture = new Fixture(wrongFolderReference: true);

        EmailStoreThunderbirdMigrationReport result = Migrate(fixture);

        AssertPublished(result);
        Assert.True(result.HasLoss);
        Assert.Equal(2, result.InspectedItems);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_PST_CONTENTS_ITEM_INCONSISTENT");
    }

    [Fact]
    public void WarnSkipsAnUnreadableMessageAndRecordsItInTheManifest() {
        using var fixture = new Fixture(unreadableInboxMessage: true);

        EmailStoreThunderbirdMigrationReport result = Migrate(fixture);

        Assert.True(result.IsCommitted);
        Assert.True(result.HasLoss);
        Assert.Equal(2, result.InspectedItems);
        Assert.Equal(1, result.WrittenItems);
        Assert.Equal(1, result.SkippedItems);
        const string code = "EMAIL_STORE_MAILBOX_MIGRATION_READ_FAILED";
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == code);
        Assert.Single(File.ReadLines(Path.Combine(fixture.Destination, "officeimo-mailbox-manifest.tsv")),
            row => row.StartsWith("skip\t", StringComparison.Ordinal) && row.EndsWith(code, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(OfficeLossPolicy.Fail, false)]
    [InlineData(OfficeLossPolicy.Report, true)]
    public void DiagnosticLimitRetainsTheFirstOverflowSourceError(OfficeLossPolicy policy, bool publishes) {
        using var fixture = new Fixture(withoutMessageProperties: true, overflowingDiagnostics: true);

        EmailStoreThunderbirdMigrationReport result = EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, new EmailStoreThunderbirdMigrationOptions { LossPolicy = policy });

        Assert.Equal(publishes, result.IsCommitted);
        Assert.Equal(publishes, Directory.Exists(fixture.Destination));
        Assert.Equal(2, result.WrittenItems);
        Assert.True(result.HasLoss);
        Assert.Equal(256, result.Diagnostics.Count(diagnostic =>
            diagnostic.Code == "EMAIL_STORE_PST_CONTENTS_ITEM_MISSING"));
        var sourceError = Assert.Single(result.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_PST_TABLE_CONTEXT" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        Assert.Equal("folder/pst:00000602/contents", sourceError.Location);
    }

#if NET8_0_OR_GREATER
    [Fact]
    public void MigrationFileTypeGuardRejectsAUnixDeviceBeforeOpeningIt() {
        if (!OperatingSystem.IsLinux() && !OperatingSystem.IsMacOS()) return;

        Assert.Throws<InvalidDataException>(() => ThunderbirdMigrationPaths.RequireFile("/dev/null"));
    }
#endif

    [Fact]
    public void StrictMigrationRejectsDuplicateSourceRowsEvenWhenTheFolderCountMatches() {
        using var fixture = new Fixture(duplicateInboxReference: true, withoutMessageProperties: true);

        EmailStoreThunderbirdMigrationReport result = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination);

        Assert.False(result.IsCommitted);
        Assert.True(result.HasLoss);
        Assert.Equal(3, result.InspectedItems);
        Assert.Equal(2, result.WrittenItems);
        Assert.Equal(1, result.SkippedItems);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == Duplicate);
        Assert.False(Directory.Exists(fixture.Destination));
    }

    [Fact]
    public void ResumeSkipsDuplicateOfAnAlreadyCheckpointedMessage() {
        using var fixture = new Fixture(duplicateInboxReference: true);
        using var cancellation = new CancellationTokenSource();
        Assert.ThrowsAny<OperationCanceledException>(() => EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, Options(false, new CancelAfterFirstMessage(cancellation)), cancellation.Token));

        EmailStoreThunderbirdMigrationReport result = Migrate(fixture, resume: true);

        AssertPublished(result);
        Assert.True(result.WasResumed);
        Assert.True(result.HasLoss);
        Assert.Equal(3, result.InspectedItems);
        Assert.Equal(1, result.SkippedItems);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == Duplicate);
        string manifest = Path.Combine(fixture.Destination, "officeimo-mailbox-manifest.tsv");
        Assert.Single(File.ReadLines(manifest),
            row => row.StartsWith("skip\t", StringComparison.Ordinal) && row.EndsWith(Duplicate, StringComparison.Ordinal));
        string inbox = Path.Combine(fixture.Destination, "Local Folders", "Root.sbd", "Inbox");
        Assert.Equal("Inbox message", Assert.Single(new EmailMailboxReader().ReadEntries(inbox)).Entry.Document.Subject);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ResumeCleansAnEmptySpentWorkspaceAndPreservesUnexpectedEntries(bool hasUnknownFile) {
        using var fixture = new Fixture();
        EmailStoreThunderbirdMigrationReport published = Migrate(fixture);
        AssertPublished(published);
        Directory.CreateDirectory(published.CheckpointDirectory);
        string unknown = Path.Combine(published.CheckpointDirectory, ".officeimo-" + Guid.NewGuid().ToString("N") + ".tmp");
        if (hasUnknownFile) File.WriteAllText(unknown, "keep");

        EmailStoreThunderbirdMigrationReport resumed = Migrate(fixture, resume: true);

        AssertPublished(resumed);
        Assert.True(resumed.WasResumed);
        Assert.Equal(hasUnknownFile, Directory.Exists(published.CheckpointDirectory));
        if (hasUnknownFile) Assert.Equal("keep", File.ReadAllText(unknown));
    }

    [Fact]
    public void ResumeReplacesAnInterruptedCheckpointWriteAndCleansTheWorkspace() {
        using var fixture = new Fixture();
        using var cancellation = new CancellationTokenSource();
        EmailStoreThunderbirdMigrationPlan plan = EmailStore.PlanThunderbirdMigration(fixture.Source, fixture.Destination);
        Assert.ThrowsAny<OperationCanceledException>(() => EmailStore.MigrateToThunderbird(fixture.Source,
            fixture.Destination, Options(false, new CancelAfterFirstMessage(cancellation)), cancellation.Token));
        Assert.True(File.Exists(Path.Combine(plan.CheckpointDirectory, "checkpoint.bin")));
        File.WriteAllBytes(Path.Combine(plan.CheckpointDirectory, "checkpoint.pending"), new byte[] { 1, 0 });

        EmailStoreThunderbirdMigrationReport result = Migrate(fixture, resume: true);

        AssertPublished(result);
        Assert.True(result.WasResumed);
        Assert.False(Directory.Exists(plan.CheckpointDirectory));
    }

    [Fact]
    public void ResumePlanAndRunRejectAFileAtTheCheckpointPath() {
        using var fixture = new Fixture();
        string workspace = EmailStore.PlanThunderbirdMigration(fixture.Source, fixture.Destination).CheckpointDirectory;
        File.WriteAllText(workspace, "existing file");
        var options = Options(resume: true);

        EmailStoreThunderbirdMigrationPlan plan = EmailStore.PlanThunderbirdMigration(fixture.Source, fixture.Destination, options);
        EmailStoreThunderbirdMigrationReport report = EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, options);

        const string invalidCheckpoint = "EMAIL_STORE_MAILBOX_MIGRATION_CHECKPOINT_INVALID";
        Assert.False(plan.CanMigrate);
        Assert.Contains(plan.Diagnostics, diagnostic => diagnostic.Code == invalidCheckpoint &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Error && diagnostic.Location == workspace);
        Assert.False(report.IsCommitted);
        Assert.False(report.WasResumed);
        Assert.Equal(0, report.InspectedItems);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == invalidCheckpoint);
        Assert.Equal("existing file", File.ReadAllText(workspace));
        Assert.False(Directory.Exists(fixture.Destination));
    }

    private static EmailStoreThunderbirdMigrationOptions Options(bool resume, IProgress<OfficeProgress>? progress = null) =>
        new EmailStoreThunderbirdMigrationOptions { LossPolicy = OfficeLossPolicy.Report, Resume = resume, CheckpointInterval = 1, Progress = progress };

    private static EmailStoreThunderbirdMigrationReport Migrate(Fixture fixture, bool resume = false) =>
        EmailStore.MigrateToThunderbird(fixture.Source, fixture.Destination, Options(resume));

    private static void AssertPublished(EmailStoreThunderbirdMigrationReport result) {
        string diagnostics = string.Join(Environment.NewLine, result.Diagnostics.Select(item => item.Message));
        Assert.True(result.IsCommitted, diagnostics);
        Assert.Equal(2, result.WrittenItems);
        var verification = Assert.IsType<EmailStoreThunderbirdMigrationVerification>(result.Verification);
        Assert.True(verification.IsSuccessful);
        Assert.Equal(2, verification.ItemCount);
    }

    private sealed class CancelAfterFirstMessage : IProgress<OfficeProgress> {
        private readonly CancellationTokenSource _cancellation;

        internal CancelAfterFirstMessage(CancellationTokenSource cancellation) => _cancellation = cancellation;

        public void Report(OfficeProgress value) {
            if (value.CompletedCount == 1) _cancellation.Cancel();
        }
    }

    private sealed class Fixture : IDisposable {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-mailbox-recovery-" + Guid.NewGuid().ToString("N"));

        internal Fixture(bool negativeInboxCount = false, bool wrongFolderReference = false,
            bool duplicateInboxReference = false, bool withoutMessageProperties = false,
            bool overflowingDiagnostics = false, bool unreadableInboxMessage = false) {
            Directory.CreateDirectory(_root);
            try {
                using var pst = new PstWriterFile(Source);
                int inboxCount = wrongFolderReference || duplicateInboxReference ? 2 : 1;
                var nodes = new[] {
                    Folder(pst, RootNid, RootNid, "Root", 0),
                    Folder(pst, InboxNid, RootNid, "Inbox", negativeInboxCount ? -1 : inboxCount),
                    Folder(pst, ArchiveNid, RootNid, "Archive", 1),
                    Message(pst, InboxMessageNid, InboxNid, withoutMessageProperties ? null : "Inbox message"),
                    Message(pst, ArchiveMessageNid, ArchiveNid, withoutMessageProperties ? null : "Archive message"),
                    InboxContents(pst, wrongFolderReference, duplicateInboxReference, overflowingDiagnostics),
                    overflowingDiagnostics
                        ? MalformedContents(pst, ArchiveNid, new[] { ArchiveMessageNid }, invalidFinalIndex: true)
                        : Contents(pst, ArchiveNid, new[] { ArchiveMessageNid })
                };
                if (unreadableInboxMessage) {
                    // Recipients and attachments are listed in a block of another kind. The message reads its own properties here.
                    int message = Array.FindIndex(nodes, node => node.Nid == InboxMessageNid);
                    nodes[message] = new PstWriterNode(InboxMessageNid, InboxNid, nodes[message].DataBid, nodes[message].DataBid);
                }
                PstWriterTreeRoot nbt = pst.WriteNodeTree(nodes);
                PstWriterTreeRoot bbt = pst.WriteBlockTree();
                pst.FinalizeFile(nbt, bbt, nodes);
            } catch {
                Dispose();
                throw;
            }
        }

        internal string Source => Path.Combine(_root, "source.pst");
        internal string Destination => Path.Combine(_root, "import");

        public void Dispose() => Directory.Delete(_root, recursive: true);

        private static PstWriterNode Folder(PstWriterFile file, uint nid, uint parent, string name, int count) =>
            PropertyNode(file, nid, parent, new MapiProperty(0x3001, MapiPropertyType.Unicode, name),
                new MapiProperty(0x3602, MapiPropertyType.Integer32, count));

        private static PstWriterNode Message(PstWriterFile file, uint nid, uint parent, string? subject) =>
            subject == null ? PropertyNode(file, nid, parent) : PropertyNode(file, nid, parent,
                new MapiProperty(0x001A, MapiPropertyType.Unicode, "IPM.Note"),
                new MapiProperty(0x0037, MapiPropertyType.Unicode, subject),
                new MapiProperty(0x1000, MapiPropertyType.Unicode, "Readable body"));

        private static PstWriterNode PropertyNode(PstWriterFile file, uint nid, uint parent, params MapiProperty[] properties) {
            PstWriterContextResult context = PstPropertyContextWriter.Write(file, properties, 65001,
                null, null, null, null, "migration recovery properties");
            return new PstWriterNode(nid, parent, context.DataBid, context.SubnodeBid);
        }

        private static PstWriterNode Contents(PstWriterFile file, uint folder, uint[] messageIds) {
            PstWriterContextResult table = PstTableContextWriter.Write(file,
                messageIds.Select(nid => new PstWriterTableRow(nid, Array.Empty<MapiProperty>())),
                65001, Array.Empty<MapiProperty>(), null, "migration recovery contents");
            return new PstWriterNode((folder & ~0x1FU) | 0x0EU, 0, table.DataBid, table.SubnodeBid);
        }

        private static PstWriterNode InboxContents(PstWriterFile file, bool wrongFolderReference,
            bool duplicateInboxReference, bool overflowingDiagnostics) {
            if (duplicateInboxReference) {
                // Distinct matrix rows can still reference the same source item.
                return MalformedContents(file, InboxNid, new[] { InboxMessageNid, InboxMessageNid }, invalidFinalIndex: false);
            }
            if (overflowingDiagnostics) {
                var ids = new uint[258];
                ids[0] = InboxMessageNid;
                for (int index = 1; index < ids.Length; index++) ids[index] = 0x1004U + (uint)index * 0x20U;
                return MalformedContents(file, InboxNid, ids, invalidFinalIndex: true);
            }
            return Contents(file, InboxNid, wrongFolderReference
                ? new[] { InboxMessageNid, ArchiveMessageNid } : new[] { InboxMessageNid });
        }

        private static PstWriterNode MalformedContents(PstWriterFile file, uint folder, uint[] messageIds, bool invalidFinalIndex) {
            const int rowSize = 5;
            var heap = new PstWriterHeap(0x7C);
            int rowCount = messageIds.Length + (invalidFinalIndex ? 1 : 0);
            var rowIndex = new byte[8 * rowCount];
            for (int index = 0; index < rowCount; index++) {
                EmailBinary.WriteUInt32(rowIndex, index * 8, messageIds[0] + (uint)index * 0x20U);
                EmailBinary.WriteUInt32(rowIndex, index * 8 + 4, (uint)index);
            }
            var rowIndexHeader = new byte[8];
            PstWriterBth.Complete(heap, rowIndexHeader, 4, 4, rowIndex);
            var rowMatrix = new byte[messageIds.Length * rowSize];
            for (int index = 0; index < messageIds.Length; index++) {
                int offset = index * rowSize;
                EmailBinary.WriteUInt32(rowMatrix, offset, messageIds[index]);
                rowMatrix[offset + 4] = 0x80;
            }
            var info = new byte[30];
            info[0] = 0x7C;
            info[1] = 1;
            EmailBinary.WriteUInt16(info, 2, 4);
            EmailBinary.WriteUInt16(info, 4, 4);
            EmailBinary.WriteUInt16(info, 6, 4);
            EmailBinary.WriteUInt16(info, 8, rowSize);
            EmailBinary.WriteUInt32(info, 10, heap.Add(rowIndexHeader));
            EmailBinary.WriteUInt32(info, 14, heap.Add(rowMatrix));
            EmailBinary.WriteUInt32(info, 22, 0x67F20003); // PidTagLtpRowId
            info[28] = 4;
            return new PstWriterNode((folder & ~0x1FU) | 0x0EU, 0, file.WriteDataTreeBlocks(heap.Build(heap.Add(info))));
        }
    }
}
