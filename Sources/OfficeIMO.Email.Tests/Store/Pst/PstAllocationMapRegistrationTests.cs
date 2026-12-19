namespace OfficeIMO.Email.Store.Tests;

public sealed class PstAllocationMapRegistrationTests {
    private const long FirstAmapOffset = 0x4400;
    private const long FirstPmapOffset = 0x4600;
    private const long AmapInterval = 0x3E000;
    private const long FirstFmapOffset = 0x1F04800;
    private const long FmapInterval = 0x7820000;
    private const long FirstFpmapOffset = 0x7C004800;
    private const long SecondFpmapOffset = 0x25C804800;

    [Fact]
    public void RepeatedOrLowerHorizonsDoNotRewriteRegisteredPages() {
        WithWriterFile(file => {
            PstAllocationMapTestSupport.CountingFileStream counted = PstAllocationMapTestSupport.CountMapWrites(file);

            PstAllocationMapTestSupport.RegisterThrough(file, file.Length);
            PstAllocationMapTestSupport.RegisterThrough(file, FirstAmapOffset);
            PstAllocationMapTestSupport.RegisterThrough(file, file.Length);

            Assert.Equal(0, counted.WriteCalls);
        });
    }

    [Fact]
    public void GrowthRegistersEachNewAmapAndPmapPageOnce() {
        WithWriterFile(file => {
            PstAllocationMapTestSupport.CountingFileStream counted = PstAllocationMapTestSupport.CountMapWrites(file);
            long end = FirstAmapOffset + AmapInterval * 9 + 1;

            PstAllocationMapTestSupport.RegisterThrough(file, end);
            Assert.Equal(10, counted.WriteCalls); // Nine new AMaps and one new PMap.
            PstWriterAllocationMap map = PstAllocationMapTestSupport.Field<PstWriterAllocationMap>(file, "_allocationMap");
            for (int index = 0; index <= 9; index++) {
                Assert.Equal(0xFF, map.Read(index)[0]);
            }
            Assert.Equal(0xFF, map.Read(0)[1]);
            Assert.Equal(0xFF, map.Read(8)[1]);

            PstAllocationMapTestSupport.RegisterThrough(file, FirstAmapOffset);
            PstAllocationMapTestSupport.RegisterThrough(file, end);
            Assert.Equal(10, counted.WriteCalls);
        });
    }

    [Theory]
    [InlineData(FirstAmapOffset + AmapInterval)]
    [InlineData(FirstPmapOffset + AmapInterval * 8)]
    [InlineData(FirstFmapOffset)]
    [InlineData(FirstFmapOffset + FmapInterval)]
    [InlineData(FirstFpmapOffset)]
    [InlineData(SecondFpmapOffset)]
    public void MapPageIsRegisteredOnlyWhenTheHorizonPassesItsOffset(long pageOffset) {
        WithWriterFile(file => {
            PstAllocationMapTestSupport.RegisterThrough(file, pageOffset);
            PstAllocationMapTestSupport.CountingFileStream counted = PstAllocationMapTestSupport.CountMapWrites(file);

            PstAllocationMapTestSupport.RegisterThrough(file, pageOffset);
            Assert.Equal(0, counted.WriteCalls);
            PstAllocationMapTestSupport.RegisterThrough(file, pageOffset + 1);
            Assert.Equal(1, counted.WriteCalls);
            PstAllocationMapTestSupport.RegisterThrough(file, pageOffset + 1);
            Assert.Equal(1, counted.WriteCalls);
        });
    }

    [Theory]
    [InlineData(48, false)]
    [InlineData(49, true)]
    public void Checkpoint_preflight_rejects_a_block_whose_aligned_extent_reaches_fpmap(int payloadBytes, bool overlaps) {
        string directory = TemporaryDirectory();
        string workingPath = Path.Combine(directory, "working.pst");
        try {
            using (var journal = new PstWriterBlockJournal(workingPath + ".blocks")) {
                journal.Add(new PstWriterBlock(0x100u, FirstFpmapOffset - 64, payloadBytes, 1));
                journal.PreserveOnDispose();
            }
            long horizon = FirstFpmapOffset + 1024;
            var checkpoint = new PstWriterFileCheckpoint(horizon, horizon, 0x104, 0x100, 1, new uint[32]);

            if (overlaps) {
                NotSupportedException error = Assert.Throws<NotSupportedException>(() =>
                    PstWriterFile.ValidateCheckpointFreeMapReservation(workingPath, checkpoint));
                Assert.Contains("Free Page Map", error.Message);
            } else {
                PstWriterFile.ValidateCheckpointFreeMapReservation(workingPath, checkpoint);
            }
        } finally { DeleteDirectory(directory); }
    }

    [Fact]
    public void ResumeReconstructsTheHorizonAndPreservesItemsAttachmentsAndApplicationState() {
        string directory = TemporaryDirectory();
        string path = Path.Combine(directory, "resumed.pst");
        string checkpoint = Path.Combine(directory, "writer.checkpoint");
        byte[] expectedState = System.Text.Encoding.UTF8.GetBytes("synthetic-ordinal=40");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint, CheckpointIntervalItems = int.MaxValue })) {
                EmailStoreFolderId folder = writer.AddFolder("Original");
                for (int index = 0; index < 40; index++) writer.AddItem(folder, CreateMessage(index));
                writer.Checkpoint(expectedState);
            }

            using (EmailStorePstWriter resumed = EmailStorePstWriter.Resume(checkpoint, out byte[]? state)) {
                Assert.Equal(expectedState, state);
                PstWriterFile file = PstAllocationMapTestSupport.WriterFile(resumed);
                PstAllocationMapTestSupport.CountingFileStream counted = PstAllocationMapTestSupport.CountMapWrites(file);
                PstAllocationMapTestSupport.RegisterThrough(file,
                    PstAllocationMapTestSupport.Field<long>(file, "_nextOffset"));
                Assert.Equal(0, counted.WriteCalls);

                resumed.AddItem(resumed.AddFolder("After resume"), CreateMessage(40));
                EmailStorePstWriteReport report = resumed.Complete();
                Assert.Equal(41, report.ItemCount);
                Assert.False(report.HasErrors);
                Assert.False(report.HasLoss);
            }

            using EmailStoreSession session = EmailStoreSession.Open(path,
                new EmailStoreReaderOptions { RetainAttachmentContent = true });
            EmailDocument[] documents = session.EnumerateItems().Select(item => session.ReadItem(item).Document).ToArray();
            Assert.Equal(41, documents.Length);
            for (int index = 0; index < 41; index++) {
                EmailDocument document = Assert.Single(documents, item => item.Subject == "Synthetic " + index);
                Assert.Equal("Body " + index, document.Body.Text);
                EmailAttachment attachment = Assert.Single(document.Attachments);
                Assert.Equal("payload.bin", attachment.FileName);
                Assert.Equal(Enumerable.Repeat((byte)index, 64 * 1024).ToArray(), attachment.Content);
            }
            Assert.Contains(session.FolderCatalog.All, item => item.Name == "Original");
            Assert.Contains(session.FolderCatalog.All, item => item.Name == "After resume");
            Assert.False(File.Exists(checkpoint));
        } finally { DeleteDirectory(directory); }
    }

    [Fact]
    public void Resumed_writer_preserves_the_attachment_and_validation_detects_free_map_damage() {
        string directory = TemporaryDirectory();
        string path = Path.Combine(directory, "fmap.pst");
        string checkpoint = Path.Combine(directory, "writer.checkpoint");
        byte[] payload = Enumerable.Repeat((byte)0x5A, 33 * 1024 * 1024).ToArray();
        const string subject = "Free Map attachment";
        string folder;
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path,
                new EmailStorePstWriterOptions { CheckpointPath = checkpoint })) {
                folder = writer.AddFolder("Free Map").Value;
                var message = EmailDocument.Create().Subject(subject).MessageClass("IPM.Note");
                message.AddAttachment(new EmailAttachment {
                    FileName = "crossing.bin", Content = payload, Length = payload.Length
                });
                writer.AddItem(new EmailStoreFolderId(folder), message);
                writer.Checkpoint();
            }

            using (EmailStorePstWriter writer = EmailStorePstWriter.Resume(checkpoint)) {
                writer.AddItem(new EmailStoreFolderId(folder), EmailDocument.Create().Subject("After checkpoint"));
                writer.Complete();
            }

            using (var file = File.OpenRead(path))
            using (var reader = new BinaryReader(file)) {
                file.Position = FirstFmapOffset - 1024 + 2;
                Assert.Equal(0xFF, reader.ReadByte()); // The AMap reserves all eight FMap slots.
                file.Position = FirstFmapOffset;
                byte[] map = reader.ReadBytes(512);
                Assert.Equal(512, map.Length);
                Assert.All(map.Take(496), value => Assert.Equal(0xFF, value));
                Assert.Equal(0x82, map[496]);
                Assert.Equal(0x82, map[497]);
                Assert.Equal(0, PstBinary.UInt16(map, 498));
                Assert.Equal(PstCrc32.Compute(map, 0, 496), PstBinary.UInt32(map, 500));
                Assert.Equal((ulong)FirstFmapOffset, PstBinary.UInt64(map, 504));
            }

            var validation = new EmailStoreValidationOptions {
                Mode = EmailStoreValidationMode.Shallow,
                VerifyStructuralIntegrity = true
            };
            using (EmailStoreSession session = EmailStoreSession.Open(path,
                new EmailStoreReaderOptions { RetainAttachmentContent = false })) {
                EmailStoreItemReference[] items = session.EnumerateItems().ToArray();
                Assert.Equal(2, items.Length);
                EmailStoreItemReference original = Assert.Single(items,
                    item => session.ReadSummary(item).Subject == subject);
                EmailStoreItem read = session.ReadItem(original);
                EmailAttachment attachment = Assert.Single(read.Document.Attachments);
                using Stream content = attachment.OpenContentStream();
                using var sha = System.Security.Cryptography.SHA256.Create();
                Assert.Equal(payload.LongLength, attachment.Length);
                Assert.Equal(sha.ComputeHash(payload), sha.ComputeHash(content));
                Assert.Equal(0, session.Validate(validation).StructuralFailures);
            }

            using (FileStream output = File.OpenWrite(path)) {
                output.Position = FirstFmapOffset;
                output.WriteByte(0); // Damage the page data while leaving its CRC unchanged.
            }
            using EmailStoreSession damaged = EmailStoreSession.Open(path);
            EmailStoreValidationReport report = damaged.Validate(validation);
            Assert.Equal(1, report.StructuralFailures);
            Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_PST_PAGE_CRC");
        } finally { DeleteDirectory(directory); }
    }

    private static EmailDocument CreateMessage(int index) {
        var document = EmailDocument.Create().Subject("Synthetic " + index).MessageClass("IPM.Note");
        document.Body.Text = "Body " + index;
        document.AddAttachment(new EmailAttachment {
            FileName = "payload.bin", Content = Enumerable.Repeat((byte)index, 64 * 1024).ToArray(), Length = 64 * 1024
        });
        return document;
    }

    private static void WithWriterFile(Action<PstWriterFile> action) {
        string directory = TemporaryDirectory();
        try {
            using var file = new PstWriterFile(Path.Combine(directory, "working.pst"));
            action(file);
        } finally { DeleteDirectory(directory); }
    }

    private static string TemporaryDirectory() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-map-registration-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        return directory;
    }

    private static void DeleteDirectory(string directory) {
        try { if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}
