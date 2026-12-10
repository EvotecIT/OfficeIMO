namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveStagedSelectionTests {
    [Fact]
    public void DiskBackedSolidSelectionRetainsRequestedOrderAndOutlivesInspection() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZip", "solid-lzma2.7z");
        ArchiveReadBatch result;
        using (ArchiveReader inspection = ArchiveReader.Open(path)) {
            int first = inspection.Entries.Single(entry => entry.RawName == "notes/café.txt").Ordinal;
            int second = inspection.Entries.Single(entry => entry.RawName == "notes/second.txt").Ordinal;
            int empty = inspection.Entries.Single(entry => entry.RawName == "notes/empty.txt").Ordinal;
            int[] selected = { second, empty, first };
            ArchiveReadPlan plan = inspection.PlanRead(selected);
            Assert.Equal(1, plan.SevenZipFolderCount);
            result = inspection.ReadMembers(selected, plan.SelectedBytes, ArchiveMemberStorage.TemporaryFile);
            Assert.Equal(selected, result.Members.Select(member => member.Entry.Ordinal));
            Assert.Equal(plan.SelectedBytes, result.SelectedBytes);
            Assert.Equal(plan.DecodedBytes, result.DecodedBytes);
        }

        using ArchiveReadBatch batch = result;
        Assert.All(batch.Members, member => { Assert.True(member.Content.CanRead); Assert.False(member.Content.CanWrite); });
        Assert.Equal(0, batch.Members[1].Content.Length);
        Assert.Equal(string.Concat(Enumerable.Repeat("Harbour lights, chapter ten.\n", 800)), Read(batch.Members[0].Content));
        Assert.Equal(string.Concat(Enumerable.Repeat("Harbour lights, chapter two.\n", 800)), Read(batch.Members[2].Content));
        Assert.Equal(-1, batch.Members[0].Content.ReadByte());
        Stream saved = batch.Members[2].Content;
        batch.Dispose();
        Assert.Empty(batch.Members);
        Assert.Throws<ObjectDisposedException>(() => saved.ReadByte());
    }

    [Fact]
    public void MissingAndIncorrectZipPasswordsHaveDistinctVerificationOutcomes() {
        using var source = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, source, new[] { ArchiveWriteEntry.File("private.txt", Encoding.UTF8.GetBytes("test content")) },
            new ZipArchiveWriterOptions { Password = "fixture password" });
        using var missing = ArchiveReader.Open(source);
        Assert.False(Assert.Throws<ArchivePasswordException>(() => missing.ReadMembers(new[] { 0 }, 64, ArchiveMemberStorage.TemporaryFile)).PasswordSupplied);
        Assert.Equal(ArchiveVerificationStatus.PasswordRequired, Assert.Single(missing.Verify().Members).Status);
        using var wrong = ArchiveReader.Open(source, new ArchiveReaderOptions { Password = "incorrect" });
        Assert.Equal(ArchiveVerificationStatus.PasswordRejected, Assert.Single(wrong.Verify().Members).Status);
    }

    [Fact]
    public void DiskBackedZipPrechecksTotalLocalWork() {
        using var source = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, source, new[] {
            ArchiveWriteEntry.File("first", new byte[64]), ArchiveWriteEntry.File("second", new byte[64])
        }, new ZipArchiveWriterOptions { Compression = ArchiveCompression.Stored });
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { MaxDecompressionWorkBytes = 200 });
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.ReadMembers(new[] { 0, 1 }, 128, ArchiveMemberStorage.TemporaryFile));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes), error.LimitName);
        Assert.Equal(0, inspection.ReadBytes);
    }

    [Fact]
    public void ZipReadOnlyExpansionBoundsAdmitInventoryButStillLimitEverySelectedRead() {
        using var source = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, source, new[] {
            ArchiveWriteEntry.File("keep.txt", new byte[] { 1, 2 }),
            ArchiveWriteEntry.File("ignore.bin", new byte[8])
        }, new ZipArchiveWriterOptions { Compression = ArchiveCompression.Stored });
        var limits = new ArchiveReaderOptions { MaxEntryBytes = 3, MaxExpandedBytes = 4 };
        Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveReader.Open(source, limits));
        limits.DeferZipExpansionLimitsUntilRead = true;
        using var inspection = ArchiveReader.Open(source, limits);
        Assert.Equal(2, inspection.Entries.Count);
        int[] oversized = { 1 };
        Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.PlanRead(oversized));
        Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.ReadMembers(oversized, 8));
        Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.ReadMembers(oversized, 8, ArchiveMemberStorage.TemporaryFile));
        Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.OpenRead(1));
        Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.CopyTo(1, Stream.Null));
        Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.Verify(oversized));
        Assert.Equal(0, inspection.ReadBytes);
        using var selected = inspection.ReadMembers(new[] { 0 }, 2, ArchiveMemberStorage.TemporaryFile);
        Assert.Equal(1, selected.Members[0].Content.ReadByte());
        Assert.Equal(2, selected.Members[0].Content.ReadByte());
        Assert.Equal(-1, selected.Members[0].Content.ReadByte());
    }

    [Fact]
    public void SevenZipDefersOnlyMemberSizeAndStillVerifiesTheContainingFolder() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZip", "streaming-solid.7z");
        const long folderBytes = 80L * 65_536 + 513;
        var limits = new ArchiveReaderOptions { MaxEntryBytes = 513, MaxExpandedBytes = folderBytes };
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes),
            Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveReader.Open(path, limits)).LimitName);

        limits.DeferSevenZipEntrySizeLimitUntilRead = true;
        using var inspection = ArchiveReader.Open(path, limits);
        int small = inspection.Entries.Single(entry => entry.RawName == "a-small.bin").Ordinal;
        int large = inspection.Entries.Single(entry => entry.RawName == "z-large.bin").Ordinal;
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes),
            Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.PlanRead(new[] { large })).LimitName);
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes),
            Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.OpenRead(large)).LimitName);
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes),
            Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.CopyTo(large, Stream.Null)).LimitName);
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes),
            Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.Verify(new[] { small, large })).LimitName);
        Assert.Equal(0, inspection.ReadBytes);

        limits.MaxExpandedBytes = folderBytes - 1;
        using var tooSmall = ArchiveReader.Open(path, limits);
        Assert.Equal(nameof(ArchiveReaderOptions.MaxExpandedBytes),
            Assert.Throws<OfficeInspectionResourceLimitException>(() => tooSmall.ReadMembers(new[] { small }, 513, ArchiveMemberStorage.TemporaryFile)).LimitName);
        Assert.Equal(0, tooSmall.ReadBytes);

        using var selected = inspection.ReadMembers(new[] { small }, 513, ArchiveMemberStorage.TemporaryFile);
        Assert.Equal(folderBytes, selected.DecodedBytes);
        using var sha = System.Security.Cryptography.SHA256.Create();
        byte[] digest = sha.ComputeHash(Assert.Single(selected.Members).Content);
        Assert.Equal("ab182cb13c8d36bff940ecd402025009b617ea9a1d8917d6f1e6615d7ba4da3b",
            BitConverter.ToString(digest).Replace("-", "").ToLowerInvariant());
    }

    [Fact]
    public void DiskBackedCabinetSelectionRejectsAnOversizedSpoolBeforeAnyDecoding() {
        byte[] source = ArchiveFixtures.StoredCab(("one", Encoding.UTF8.GetBytes("abc")), ("two", Encoding.UTF8.GetBytes("defg")));
        int[] ordinals = { 1, 0 };
        using var tooSmall = ArchiveReader.Open(new MemoryStream(source), new ArchiveReaderOptions { MaxTemporaryBytes = 6 });
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => tooSmall.ReadMembers(ordinals, 7, ArchiveMemberStorage.TemporaryFile));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxTemporaryBytes), error.LimitName);
        Assert.Equal(0, tooSmall.ReadBytes);

        using var inspection = ArchiveReader.Open(new MemoryStream(source), new ArchiveReaderOptions { MaxTemporaryBytes = 7 });
        using ArchiveReadBatch batch = inspection.ReadMembers(ordinals, 7, ArchiveMemberStorage.TemporaryFile);
        Assert.Equal(7, batch.DecodedBytes);
        Assert.Equal("defg", Read(batch.Members[0].Content));
        Assert.Equal("abc", Read(batch.Members[1].Content));
    }

    private static string Read(Stream source) {
        using var reader = new StreamReader(source, Encoding.UTF8, true, 1024, leaveOpen: true);
        return reader.ReadToEnd();
    }
}
