using OfficeIMO.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreMailboxMigrationRecoveryTests {
    private const uint RootNid = 0x122;
    private const uint InboxNid = 0x602;
    private const uint ArchiveNid = 0x622;
    private const uint InboxMessageNid = 0x604;
    private const uint ArchiveMessageNid = 0x624;
    private const string ReadFailed = "EMAIL_STORE_MAILBOX_MIGRATION_READ_FAILED";

    [Fact]
    public void MigrationTreatsNegativeFolderCountAsUnknown() {
        using var fixture = new Fixture(negativeInboxCount: true);

        EmailStoreMailboxMigrationReport result = Migrate(fixture);

        AssertPublished(result);
        Assert.Equal(0, result.SkippedItems);
        Assert.DoesNotContain(result.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_MAILBOX_MIGRATION_FOLDER_COUNT");
    }

    [Fact]
    public void WarnSkipsACrossFolderReferenceAndStillPublishesValidMessages() {
        using var fixture = new Fixture(wrongFolderReference: true);

        EmailStoreMailboxMigrationReport result = Migrate(fixture);

        AssertPublished(result);
        Assert.True(result.HasLoss);
        Assert.Equal(3, result.InspectedItems);
        Assert.Equal(1, result.SkippedItems);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == ReadFailed);
        string manifest = Path.Combine(fixture.Destination, "officeimo-mailbox-manifest.tsv");
        Assert.Contains(File.ReadLines(manifest),
            row => row.StartsWith("skip\t", StringComparison.Ordinal) && row.EndsWith(ReadFailed, StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ResumeCleansAnEmptySpentWorkspaceAndPreservesUnexpectedEntries(bool hasUnknownFile) {
        using var fixture = new Fixture();
        EmailStoreMailboxMigrationReport published = Migrate(fixture);
        AssertPublished(published);
        Directory.CreateDirectory(published.CheckpointDirectory);
        string unknown = Path.Combine(published.CheckpointDirectory, ".officeimo-" + Guid.NewGuid().ToString("N") + ".tmp");
        if (hasUnknownFile) File.WriteAllText(unknown, "keep");

        EmailStoreMailboxMigrationReport resumed = Migrate(fixture, resume: true);

        AssertPublished(resumed);
        Assert.True(resumed.WasResumed);
        Assert.Equal(hasUnknownFile, Directory.Exists(published.CheckpointDirectory));
        if (hasUnknownFile) Assert.Equal("keep", File.ReadAllText(unknown));
    }

    [Fact]
    public void ResumeReplacesAnInterruptedCheckpointWriteAndCleansTheWorkspace() {
        using var fixture = new Fixture();
        using var cancellation = new CancellationTokenSource();
        EmailStoreMailboxMigrationPlan plan = EmailStoreConverter.PlanMailboxMigration(fixture.Source, fixture.Destination);
        Assert.ThrowsAny<OperationCanceledException>(() => EmailStoreConverter.MigrateMailbox(fixture.Source,
            fixture.Destination, Options(false), new CancelAfterFirstMessage(cancellation), cancellation.Token));
        Assert.True(File.Exists(Path.Combine(plan.CheckpointDirectory, "checkpoint.bin")));
        File.WriteAllBytes(Path.Combine(plan.CheckpointDirectory, "checkpoint.pending"), new byte[] { 1, 0 });

        EmailStoreMailboxMigrationReport result = Migrate(fixture, resume: true);

        AssertPublished(result);
        Assert.True(result.WasResumed);
        Assert.False(Directory.Exists(plan.CheckpointDirectory));
    }

    private static EmailStoreMailboxMigrationOptions Options(bool resume) =>
        new EmailStoreMailboxMigrationOptions(EmailConversionLossPolicy.Warn, resume: resume, checkpointInterval: 1);

    private static EmailStoreMailboxMigrationReport Migrate(Fixture fixture, bool resume = false) =>
        EmailStoreConverter.MigrateMailbox(fixture.Source, fixture.Destination, Options(resume));

    private static void AssertPublished(EmailStoreMailboxMigrationReport result) {
        string diagnostics = string.Join(Environment.NewLine, result.Diagnostics.Select(item => item.Message));
        Assert.True(result.IsCommitted, diagnostics);
        Assert.Equal(2, result.WrittenItems);
        var verification = Assert.IsType<EmailStoreMailboxMigrationVerification>(result.Verification);
        Assert.True(verification.IsSuccessful);
        Assert.Equal(2, verification.ItemCount);
    }

    private sealed class CancelAfterFirstMessage : IProgress<EmailStoreMailboxMigrationProgress> {
        private readonly CancellationTokenSource _cancellation;

        internal CancelAfterFirstMessage(CancellationTokenSource cancellation) => _cancellation = cancellation;

        public void Report(EmailStoreMailboxMigrationProgress value) {
            if (value.WrittenItems == 1) _cancellation.Cancel();
        }
    }

    private sealed class Fixture : IDisposable {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-mailbox-recovery-" + Guid.NewGuid().ToString("N"));

        internal Fixture(bool negativeInboxCount = false, bool wrongFolderReference = false) {
            Directory.CreateDirectory(_root);
            try {
                using var pst = new PstWriterFile(Source);
                var nodes = new[] {
                    Folder(pst, RootNid, RootNid, "Root", 0),
                    Folder(pst, InboxNid, RootNid, "Inbox", negativeInboxCount ? -1 : wrongFolderReference ? 2 : 1),
                    Folder(pst, ArchiveNid, RootNid, "Archive", 1),
                    Message(pst, InboxMessageNid, InboxNid, "Inbox message"),
                    Message(pst, ArchiveMessageNid, ArchiveNid, "Archive message"),
                    Contents(pst, InboxNid, wrongFolderReference
                        ? new[] { InboxMessageNid, ArchiveMessageNid } : new[] { InboxMessageNid }),
                    Contents(pst, ArchiveNid, new[] { ArchiveMessageNid })
                };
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

        private static PstWriterNode Message(PstWriterFile file, uint nid, uint parent, string subject) =>
            PropertyNode(file, nid, parent, new MapiProperty(0x001A, MapiPropertyType.Unicode, "IPM.Note"),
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
    }
}
