using System.Globalization;
using System.IO.Compression;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstMigrationCompletionTests {
    [Fact]
    public void ClonedVerificationPolicyKeepsAnIndependentResumeFingerprint() {
        var policy = new EmailSemanticComparisonOptions { DigestKey = new byte[16], MaxDifferences = 17 };
        var original = new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, VerificationOptions = policy };
        var copy = original.Clone();
        var cloned = Assert.IsType<EmailSemanticComparisonOptions>(copy.VerificationOptions);
        const string destination = "example.pst";
        string before = original.GetMigrationFingerprint(destination);
        Assert.Equal(before, copy.GetMigrationFingerprint(destination));
        cloned.IncludeAttachmentContent = false;
        Assert.True(policy.IncludeAttachmentContent);
        Assert.Equal(before, original.GetMigrationFingerprint(destination));
        Assert.NotEqual(before, copy.GetMigrationFingerprint(destination));
        cloned.IncludeAttachmentContent = true;
        policy.IncludeEmbeddedMessageContent = false;
        Assert.NotEqual(before, original.GetMigrationFingerprint(destination));
        policy.DigestKey = null;
        Assert.True(cloned.UsesKeyedDigest);
        Assert.Equal(before, copy.GetMigrationFingerprint(destination));
    }

    [Fact]
    public void Strict_migration_distinguishes_item_budget_from_exhaustion_and_preserves_native_folder_identity() {
        using var sandbox = new MigrationSandbox();
        string source = sandbox.PathFor("source.pst");
        string limited = sandbox.PathFor("limited.pst");
        string complete = sandbox.PathFor("complete.pst");
        CreatePst(source);

        using EmailStore input = EmailStore.Open(source);
        Assert.Equal(EmailStoreFolderClassificationSource.SourceIdentifier,
            Assert.Single(input.Folders, folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Calendar).ClassificationSource);
        Assert.Throws<InvalidOperationException>(() => input.SaveAsPst(limited,
            new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, IncludeSearchFolders = false, MaxItems = 2 }));
        Assert.False(File.Exists(limited));

        EmailStorePstExportReport report = input.SaveAsPst(complete,
            new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, IncludeSearchFolders = false, MaxItems = 3 });
        Assert.False(report.WasTruncated);
        Assert.Equal(3, report.ItemsScanned);
        Assert.False(report.HasLoss);
        Assert.True(report.Verification?.IsSuccessful);

        using EmailStore output = EmailStore.Open(complete);
        EmailStoreFolderInfo folder = Assert.Single(output.Folders, folder => folder.Name == "Terminkalender");
        Assert.Equal(EmailStoreSpecialFolderKind.Calendar, folder.SpecialFolderKind);
        Assert.Equal(EmailStoreFolderClassificationSource.SourceIdentifier, folder.ClassificationSource);
        Assert.Equal(3, output.EnumerateItems().Count());
    }

    [Fact]
    public void Cancelling_when_saving_starts_keeps_the_checkpoint() {
        using var sandbox = new MigrationSandbox();
        string source = sandbox.PathFor("source.pst");
        string destination = sandbox.PathFor("destination.pst");
        string checkpoint = sandbox.PathFor("migration.checkpoint");
        CreatePst(source);

        using (var cancellation = new CancellationTokenSource()) {
            Assert.ThrowsAny<OperationCanceledException>(() => StoreConversion.ToPst(
                source, destination, conversionOptions: new EmailStorePstExportOptions {
                    LossPolicy = OfficeLossPolicy.Fail,
                    CheckpointPath = checkpoint,
                    Progress = new InlineProgress(status => {
                        if (status.Stage == OfficeProgressStage.Saving) cancellation.Cancel();
                    })
                }, cancellationToken: cancellation.Token));
        }
        Assert.False(File.Exists(destination));

        EmailStorePstExportReport report = StoreConversion.ToPst(source, destination,
            conversionOptions: new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, CheckpointPath = checkpoint });
        Assert.True(report.WasResumed);
        Assert.True(report.Verification?.IsSuccessful);
    }

    [Fact]
    public void Resumed_migration_reports_uninspected_source_items_even_when_all_written_items_verify() {
        using var sandbox = new MigrationSandbox();
        string source = sandbox.PathFor("source.pst");
        string destination = sandbox.PathFor("destination.pst");
        string checkpoint = sandbox.PathFor("migration.checkpoint");
        CreatePst(source);

        using (var cancellation = new CancellationTokenSource()) {
            var progress = new InlineProgress(status => {
                if (status.CompletedCount == 2) cancellation.Cancel();
            });
            Assert.ThrowsAny<OperationCanceledException>(() => StoreConversion.ToPst(
                source, destination, conversionOptions: new EmailStorePstExportOptions {
                    LossPolicy = OfficeLossPolicy.Report,
                    CheckpointPath = checkpoint,
                    IncludeSearchFolders = false,
                    MaxItems = 2,
                    CheckpointInterval = 1,
                    Progress = progress
                }, cancellationToken: cancellation.Token));
        }
        Assert.True(File.Exists(checkpoint));
        Assert.False(File.Exists(destination));

        EmailStorePstExportReport report = StoreConversion.ToPst(source, destination,
            conversionOptions: new EmailStorePstExportOptions {
                LossPolicy = OfficeLossPolicy.Report,
                CheckpointPath = checkpoint,
                IncludeSearchFolders = false,
                MaxItems = 2,
                CheckpointInterval = 1
            });
        Assert.True(report.WasResumed);
        Assert.True(report.WasTruncated);
        Assert.Equal(2, report.ItemsScanned);
        Assert.Equal(2, report.ItemsWritten);
        Assert.Equal(0, report.ItemsSkipped);
        Assert.True(report.HasLoss);
        Assert.True(report.Verification?.IsSuccessful);
        Assert.Contains(report.NativeDiagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_PST_CONVERT_ITEM_LIMIT");
        Assert.False(File.Exists(checkpoint));
        using EmailStore output = EmailStore.Open(destination);
        Assert.Equal(2, output.EnumerateItems().Count());
        Assert.Contains(output.Folders, folder => folder.Name == "Terminkalender" &&
            folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Calendar &&
            folder.ClassificationSource == EmailStoreFolderClassificationSource.SourceIdentifier);
    }

    [Fact]
    public void Strict_migration_rejects_source_catalog_omissions_even_when_no_items_reach_the_writer() {
        using var sandbox = new MigrationSandbox();
        string source = sandbox.PathFor("source.olm");
        string destination = sandbox.PathFor("destination.pst");
        using (var stream = File.Create(source))
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create))
        using (var entry = new StreamWriter(archive.CreateEntry("Local/com.microsoft.__Messages/Inbox/message.xml").Open())) {
            entry.Write("<emails><email>");
        }

        using EmailStore input = EmailStore.Open(source);
        Assert.Contains(input.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_OLM_XML_INVALID");
        Assert.Throws<InvalidOperationException>(() => input.SaveAsPst(destination,
            new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.False(File.Exists(destination));

        EmailStorePstExportReport report = input.SaveAsPst(destination,
            new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report });
        Assert.Equal(0, report.ItemsWritten);
        Assert.True(report.HasLoss);
        Assert.Contains(report.NativeDiagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_OLM_XML_INVALID");
    }

    [Fact]
    public void Manifest_conflict_during_migration_preserves_existing_destination() {
        using var sandbox = new MigrationSandbox();
        string source = sandbox.PathFor("source.pst");
        string destination = sandbox.PathFor("destination.pst");
        string manifest = sandbox.PathFor("verification.tsv");
        CreatePst(source);
        CreatePst(destination, 1);
        byte[] destinationBytes = File.ReadAllBytes(destination);
        var progress = new InlineProgress(status => {
            if (status.CompletedCount == 1) Directory.CreateDirectory(manifest);
        });

        Exception? error = Record.Exception(() => StoreConversion.ToPst(source, destination,
            conversionOptions: new EmailStorePstExportOptions {
                LossPolicy = OfficeLossPolicy.Fail,
                CheckpointPath = null,
                IncludeSearchFolders = false,
                VerificationManifestPath = manifest,
                Progress = progress
            }));
        Assert.True(error is IOException or UnauthorizedAccessException, error?.ToString());
        Assert.True(Directory.Exists(manifest));
        Assert.Equal(destinationBytes, File.ReadAllBytes(destination));
    }

    [Fact]
    public void Late_PST_destination_conflict_rolls_back_new_manifest() {
        using var sandbox = new MigrationSandbox();
        string source = sandbox.PathFor("source.pst");
        string destination = sandbox.PathFor("destination.pst");
        string manifest = sandbox.PathFor("verification.tsv");
        CreatePst(source);
        const string concurrentContents = "another writer";
        var progress = new InlineProgress(status => {
            if (status.CompletedCount == 1) File.WriteAllText(destination, concurrentContents);
        });

        Assert.ThrowsAny<IOException>(() => StoreConversion.ToPst(source, destination,
            conversionOptions: new EmailStorePstExportOptions {
                LossPolicy = OfficeLossPolicy.Fail,
                FileConflict = OfficeFileConflictPolicy.Fail,
                IncludeSearchFolders = false,
                VerificationManifestPath = manifest,
                Progress = progress
            }));
        Assert.Equal(concurrentContents, File.ReadAllText(destination));
        Assert.False(File.Exists(manifest));
    }

    [Fact]
    public void Strict_migration_keeps_an_ordinary_nested_folder_named_Trash() {
        using var sandbox = new MigrationSandbox();
        string source = sandbox.PathFor("source.pst");
        string destination = sandbox.PathFor("destination.pst");
        CreatePstWithOrdinaryTrash(source);

        using EmailStore input = EmailStore.Open(source);
        EmailStoreFolderInfo original = Assert.Single(input.Folders, folder => folder.Name == "Trash");
        Assert.Equal(EmailStoreSpecialFolderKind.DeletedItems, original.SpecialFolderKind);
        Assert.Equal(EmailStoreFolderClassificationSource.DisplayName, original.ClassificationSource);
        var report = input.SaveAsPst(destination,
            new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, IncludeSearchFolders = false });
        Assert.True(report.Verification?.IsSuccessful);

        using EmailStore output = EmailStore.Open(destination);
        EmailStoreFolderInfo trash = Assert.Single(output.Folders, folder => folder.Name == "Trash");
        Assert.Equal("IPF.Appointment", trash.ContainerClass);
        Assert.Equal("Project archive", output.FolderCatalog.GetParent(trash.Id)?.Name);
        EmailStoreItemReference item = Assert.Single(output.EnumerateItems(new EmailStoreScope { FolderId = trash.Id }));
        Assert.Equal("Kept item", output.ReadSummary(item).Subject);
    }

    [Fact]
    public void Checkpoint_written_by_version_4_0_is_refused_and_can_be_discarded() {
        using var sandbox = new MigrationSandbox();
        string source = sandbox.PathFor("source.pst");
        string destination = sandbox.PathFor("destination.pst");
        string checkpoint = sandbox.PathFor("previous.checkpoint");
        CreatePst(source);
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(destination,
            new EmailStorePstWriterOptions { CheckpointPath = checkpoint, KeepCheckpoint = true })) {
            byte[] state = new PstConversionCheckpointState { WriterDestination = destination }.Serialize();
            Encoding.ASCII.GetBytes("OIMOMIG1").CopyTo(state, 0);
            writer.Checkpoint(state);
        }
        using EmailStore input = EmailStore.Open(source);

        NotSupportedException failure = Assert.Throws<NotSupportedException>(() =>
            input.SaveAsPst(destination, new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, CheckpointPath = checkpoint }));

        Assert.Contains("4.0", failure.Message, StringComparison.Ordinal);
        Assert.False(File.Exists(destination));
        Assert.True(File.Exists(checkpoint));
        EmailStorePstWriter.DeleteCheckpoint(checkpoint);
        Assert.False(File.Exists(checkpoint));
        Assert.False(input.SaveAsPst(destination, new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Fail, CheckpointPath = checkpoint }).WasResumed);
    }

    private static void CreatePstWithOrdinaryTrash(string path) {
        using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
        EmailStoreFolderId parent = writer.AddFolder("Project archive");
        EmailStoreFolderId folder = writer.AddFolder("Trash", parent, "IPF.Appointment");
        var document = EmailDocument.Create().Subject("Kept item").MessageClass("IPM.Note");
        document.Body.Text = "Only the folder display name resembles a default role.";
        writer.AddItem(folder, document);
        writer.Complete();
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void Staged_verification_requires_contents_table_and_node_to_agree_on_membership(
        bool associated, bool crossedFolder) {
        using var sandbox = new MigrationSandbox();
        string path = sandbox.PathFor("staged.pst");
        string folder;
        string otherFolder;
        string itemId;
        EmailStorePstWriteReport staged;
        using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
            folder = writer.AddFolder("Expected folder").Value;
            otherFolder = writer.AddFolder("Different folder").Value;
            itemId = writer.AddItem(new EmailStoreFolderId(folder), EmailDocument.Create().Subject("Test membership").MessageClass("IPM.Note"),
                isAssociated: associated).Value;
            staged = writer.Complete();
        }

        byte[] sourceBytes = File.ReadAllBytes(path);
        int rootOffset = checked((int)EmailBinary.ReadUInt64(sourceBytes, 224));
        uint editedNid = crossedFolder ? ParsePstId(itemId) : (ParsePstId(folder) & ~0x1FU) | (associated ? 0x0FU : 0x0EU);
        uint? assignedParent = crossedFolder ? ParsePstId(otherFolder) : null;
        Assert.True(EditNbtLeafEntry(sourceBytes, rootOffset, editedNid, assignedParent));
        File.WriteAllBytes(path, sourceBytes);

        using EmailStore input = EmailStore.Open(path);
        EmailStoreItemReference found = Assert.Single(input.EnumerateItems(
            new EmailStoreScope { IncludeAssociatedItems = true, IncludeOrphanedItems = true }));
        // A tolerant session still offers the item, in the folder its node names.
        Assert.Equal(crossedFolder ? otherFolder : folder, found.FolderId.Value);
        Assert.Equal(itemId, found.Id.Value);
        Assert.Equal(crossedFolder, found.IsOrphaned);
        var directReference = new EmailStoreItemReference(itemId, crossedFolder ? otherFolder : folder, associated, false);
        EmailDocument readable = input.ReadItem(directReference).Document;
        EmailSemanticComparisonOptions semantic = EmailSemanticComparisonOptions.Defaults;
        using var mappings = new PstConversionMappingJournal(path, includeSourceFingerprint: true);
        byte[] digest = EmailSemanticComparer.CreateFingerprint(readable, semantic).Digest;
        mappings.Add(1, directReference, directReference.FolderId.Value, directReference.Id.Value, digest);
        InvalidDataException failure = Assert.Throws<InvalidDataException>(() =>
            EmailStore.VerifyStagedPst(staged, mappings, semantic, maxVerificationIssues: 10,
                new List<EmailDiagnostic>(), CancellationToken.None));
        Assert.Contains("contents table", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Missing_PST_contents_item_is_incomplete_source_coverage_and_invalid_stage_evidence() {
        using var sandbox = new MigrationSandbox();
        string damaged = sandbox.PathFor("damaged.pst");
        string merged = sandbox.PathFor("merged.pst");
        EmailStorePstWriteReport staged = CreatePst(damaged, itemCount: 2);
        uint removedNid;
        using (EmailStore original = EmailStore.Open(damaged)) {
            EmailStoreItemId removedId = original.EnumerateItems().Last().Id;
            removedNid = ParsePstId(removedId.Value);
        }

        // Preserve the contents row and page CRC while making its ordinary item node unavailable.
        byte[] sourceBytes = File.ReadAllBytes(damaged);
        int rootOffset = checked((int)EmailBinary.ReadUInt64(sourceBytes, 224));
        Assert.True(EditNbtLeafEntry(sourceBytes, rootOffset, removedNid));
        File.WriteAllBytes(damaged, sourceBytes);

        using EmailStore input = EmailStore.Open(damaged);
        EmailStoreItemReference readable = Assert.Single(input.EnumerateItems());
        string? preservedSubject = input.ReadSummary(readable).Subject;
        EmailStorePstMergeReport report = EmailStore.MergeToPst(
            new[] { new EmailStoreMergeSource(damaged) }, merged);
        Assert.False(Assert.Single(report.Sources).IsComplete);
        Assert.False(report.WasTruncated);
        Assert.True(report.Verification?.IsSuccessful);
        Assert.Contains(report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_PST_CONTENTS_ITEM_MISSING" &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        using EmailStore output = EmailStore.Open(merged);
        Assert.Equal(preservedSubject, output.ReadSummary(Assert.Single(output.EnumerateItems())).Subject);

        // A matching direct item and matching item count cannot validate an incomplete staged catalog.
        EmailSemanticComparisonOptions semantic = EmailSemanticComparisonOptions.Defaults;
        using var mappings = new PstConversionMappingJournal(damaged, includeSourceFingerprint: true);
        byte[] digest = EmailSemanticComparer.CreateFingerprint(input.ReadItem(readable).Document, semantic).Digest;
        mappings.Add(1, readable, readable.FolderId.Value, readable.Id.Value, digest);
        InvalidDataException failure = Assert.Throws<InvalidDataException>(() =>
            EmailStore.VerifyStagedPst(staged, mappings, semantic, maxVerificationIssues: 10,
                new List<EmailDiagnostic>(), CancellationToken.None));
        Assert.Contains("EMAIL_STORE_PST_CONTENTS_ITEM_MISSING", failure.Message, StringComparison.Ordinal);
    }

    private static uint ParsePstId(string id) =>
        uint.Parse(id.Substring(4), NumberStyles.HexNumber, CultureInfo.InvariantCulture);

    internal static bool EditNbtLeafEntry(byte[] source, int pageOffset, uint nid, uint? parentNid = null) {
        const int pageDataLength = 496;
        int count = source[pageOffset + 488];
        int entrySize = source[pageOffset + 490];
        bool leaf = source[pageOffset + 491] == 0;
        for (int index = 0; index < count; index++) {
            int entry = pageOffset + index * entrySize;
            if (leaf && EmailBinary.ReadUInt64(source, entry) == nid) {
                if (parentNid.HasValue) {
                    EmailBinary.WriteUInt32(source, entry + 24, parentNid.Value);
                } else {
                    int tailBytes = (count - index - 1) * entrySize;
                    Buffer.BlockCopy(source, entry + entrySize, source, entry, tailBytes);
                    Array.Clear(source, entry + tailBytes, entrySize);
                    source[pageOffset + 488]--;
                }
                EmailBinary.WriteUInt32(source, pageOffset + 500, PstCrc32.Compute(source, pageOffset, pageDataLength));
                return true;
            }
            if (!leaf && EditNbtLeafEntry(source, checked((int)EmailBinary.ReadUInt64(source, entry + 16)), nid, parentNid))
                return true;
        }
        return false;
    }

    private static EmailStorePstWriteReport CreatePst(string path, int itemCount = 3) {
        using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
        EmailStoreFolderId folder = writer.AddFolder("Archive sample");
        writer.AddFolder("Terminkalender", EmailStoreSpecialFolderKind.Calendar, containerClass: "IPF.Appointment");
        for (int item = 0; item < itemCount; item++) {
            var document = EmailDocument.Create().Subject("Archive message " + item).MessageClass("IPM.Note");
            document.Body.Text = "Archive body " + item;
            writer.AddItem(folder, document);
        }
        return writer.Complete();
    }

    private sealed class InlineProgress : IProgress<OfficeProgress> {
        private readonly Action<OfficeProgress> _onProgress;
        internal InlineProgress(Action<OfficeProgress> onProgress) => _onProgress = onProgress;
        public void Report(OfficeProgress value) => _onProgress(value);
    }

    private sealed class MigrationSandbox : IDisposable {
        private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-migration-" + Guid.NewGuid().ToString("N"));
        internal MigrationSandbox() => Directory.CreateDirectory(_root);
        internal string PathFor(string name) => Path.Combine(_root, name);
        public void Dispose() => Directory.Delete(_root, recursive: true);
    }
}
