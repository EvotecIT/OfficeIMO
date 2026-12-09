namespace OfficeIMO.Archives.Tests;

public sealed partial class Rar5ArchiveTests {
    private const int CompressedSplitSize = 8200;
    private const string CompressedSplitSha256 = "fa19b87363d03c6d7702b20c00ac6aa8029813b59ac53f57efb9e042d2bf84b6";

    [Theory]
    [InlineData("crc")]
    [InlineData("blake")]
    public void ReadsAndExtractsOneCompressedMemberAcrossFourVolumes(string checksum) {
        string[] paths = CompressedSplitPaths(checksum);
        using var first = File.OpenRead(paths[0]);
        using var second = File.OpenRead(paths[1]);
        using var third = File.OpenRead(paths[2]);
        using var fourth = File.OpenRead(paths[3]);
        Stream[] volumes = { first, second, third, fourth };

        Rar5ArchiveInfo archive = ArchiveFormatReader.InspectRar5Volumes(volumes);
        Assert.Equal(4, archive.VolumeCount);
        Rar5ArchiveEntry entry = Assert.Single(archive.Entries);
        Assert.True(entry.CanRead);
        Assert.Equal("a.bin", entry.RelativePath);
        Assert.Equal(3, entry.CompressionMethod);
        Assert.Equal(4274, entry.PackedLength);
        Assert.Equal(CompressedSplitSize, entry.Length);
        foreach (Stream volume in volumes) {
            Assert.Equal(volume.Length, volume.Position);
            volume.Position = 0;
        }

        long totalInput = volumes.Sum(volume => volume.Length);
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits {
            MaxInputBytes = totalInput, MaxEntryCount = 1, MaxExpandedBytes = CompressedSplitSize, MaxSelectedBytes = CompressedSplitSize
        });
        var options = new ArchiveMemberReadOptions { OperationBudget = budget, MaxEntryBytes = CompressedSplitSize };
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadRar5Volumes(volumes, options));
        Assert.Equal(entry.RelativePath, member.RelativePath);
        Assert.Equal(CompressedSplitSize, member.Length);
        using var content = new MemoryStream(member.Data, writable: false);
        Assert.Equal(CompressedSplitSha256, Sha256(content));
        Assert.Equal(totalInput, budget.Usage.InputBytes);
        Assert.Equal(1, budget.Usage.EntryCount);
        Assert.Equal(CompressedSplitSize, budget.Usage.ExpandedBytes);
        Assert.Equal(CompressedSplitSize, budget.Usage.SelectedBytes);
        Assert.All(volumes, volume => Assert.Equal(volume.Length, volume.Position));

        using var files = new ArchiveFixtures();
        ArchiveExtractionResult extraction = ArchiveExtractor.ExtractRar5Volumes(paths, files.Destination);
        Assert.Equal(ArchiveFormat.Rar5, extraction.Format);
        Assert.Equal(entry.RelativePath, Assert.Single(extraction.Files).RelativePath);
        Assert.Equal(CompressedSplitSize, extraction.TotalBytes);
        using var extracted = File.OpenRead(Path.Combine(files.Destination, entry.RelativePath));
        Assert.Equal(CompressedSplitSha256, Sha256(extracted));
    }

    [Theory]
    [InlineData("crc", 1, "CRC-32")]
    [InlineData("crc", 2, "CRC-32")]
    [InlineData("crc", 4, "CRC-32")]
    [InlineData("blake", 1, "BLAKE2sp")]
    [InlineData("blake", 2, "BLAKE2sp")]
    [InlineData("blake", 4, "BLAKE2sp")]
    public void RejectsWrongPackedPartAndFinalUnpackedChecksumsBeforePublishing(string checksum, int partNumber, string algorithm) {
        string[] paths = CompressedSplitPaths(checksum);
        byte[] modified = File.ReadAllBytes(paths[partNumber - 1]);
        // These files have a single file header. Change only its data checksum and refresh its header CRC.
        int fileHeader = partNumber == 1 ? 16 : 17;
        int headerEnd = fileHeader + 5 + modified[fileHeader + 4];
        int digest = headerEnd - (checksum == "crc" ? 13 : 32);
        modified[digest] ^= 1;
        RefreshCrc(modified, fileHeader, headerEnd);
        using var files = new ArchiveFixtures();
        paths[partNumber - 1] = files.Package(modified);

        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.ExtractRar5Volumes(paths, files.Destination));
        Assert.Contains(algorithm, error.Message, StringComparison.Ordinal);
        Assert.Contains($"volume {partNumber}, byte offset {headerEnd}", error.Message, StringComparison.Ordinal);
        if (partNumber == 4) {
            Assert.DoesNotContain("packed RAR5 split part", error.Message, StringComparison.Ordinal);
        } else {
            Assert.Contains("packed RAR5 split part", error.Message, StringComparison.Ordinal);
        }
        Assert.False(Directory.Exists(files.Destination));
        Assert.Empty(Directory.GetDirectories(files.Root, ".officeimo-archive-*"));
    }

    private static string[] CompressedSplitPaths(string checksum) => Enumerable.Range(1, 4)
        .Select(index => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRar5",
            $"compressed-split-{checksum}.part{index}.rar"))
        .ToArray();

    [Fact]
    public void InspectsAndVerifiesOrderedVolumeSnapshotsAfterCallerStreamsClose() {
        string[] paths = SolidSplitPaths();
        long length = paths.Sum(path => new FileInfo(path).Length);
        Stream[] volumes = paths.Select(path => (Stream)File.OpenRead(path)).ToArray();
        ArchiveInspection opened;
        try {
            foreach (Stream volume in volumes) volume.Position = 1;
            opened = ArchiveInspector.OpenRar5Volumes(volumes);
            Assert.All(volumes, volume => Assert.Equal(1, volume.Position));
        } finally {
            foreach (Stream volume in volumes) volume.Dispose();
        }

        using ArchiveInspection inspection = opened;
        Assert.Equal(8, inspection.VolumeCount);
        Assert.Equal(length, inspection.InputLength);
        Assert.Equal(length, inspection.ResourceUsage.InputBytes);
        Assert.Equal(new[] { "a.bin", "b.bin", "c.bin" }, inspection.Entries.Select(entry => entry.RawName));

        int[] ordinals = { 2, 1 };
        ArchiveReadPlan plan = inspection.PlanRead(ordinals);
        Assert.Equal(ordinals, plan.Entries.Select(entry => entry.Ordinal));
        Assert.Equal(12050, plan.SelectedBytes);
        Assert.Equal(18050, plan.DecodedBytes);
        Assert.Equal(0, inspection.ReadBytes);
        ArchiveVerificationResult proof = inspection.Verify(ordinals);
        Assert.Equal(ordinals, proof.Members.Select(member => member.Entry.Ordinal));
        Assert.All(proof.Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        Assert.Equal(18050, inspection.ReadBytes);

        using ArchiveReadBatch staged = inspection.ReadMembersToTemporaryStorage(ordinals, plan.SelectedBytes);
        Assert.Equal(ordinals, staged.Members.Select(member => member.Entry.Ordinal));
        Assert.Equal(18050, staged.DecodedBytes);
        Assert.Equal("45f8d230a2c3eccf39d3c7cb4f55ea41e56a4d6ff8c825a9c19b4cf1e42faa34", Sha256(staged.Members[0].Content));

        using var output = new MemoryStream();
        inspection.CopyTo(1, output);
        output.Position = 0;
        Assert.Equal("be801ae530226d8453536a8dc89e45f741b969489b2bf455c3aac93e104c72c4", Sha256(output));
    }

    [Fact]
    public void OrderedVolumeInspectionEnforcesAggregateInputAndVolumeOrder() {
        string[] paths = CompressedSplitPaths("crc");
        long size = paths.Sum(path => new FileInfo(path).Length);
        using ArchiveInspection inspection = ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { MaxInputBytes = size });
        Assert.Equal(size, inspection.InputLength);
        Assert.Equal(4, inspection.VolumeCount);
        Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveInspector.OpenRar5Volumes(paths, new ArchiveInspectionOptions { MaxInputBytes = size - 1 }));

        (paths[1], paths[2]) = (paths[2], paths[1]);
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveInspector.OpenRar5Volumes(paths));
        Assert.Contains("volume number", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ReadsAnUnselectedSplitStarterBeforeASelectedSplitSolidContinuation() {
        string[] paths = SolidSplitPaths();
        Stream[] volumes = paths.Select(path => (Stream)File.OpenRead(path)).ToArray();
        try {
            Rar5ArchiveInfo info = ArchiveFormatReader.InspectRar5Volumes(volumes);
            Assert.Equal(8, info.VolumeCount);
            Assert.Equal(new[] { "a.bin", "b.bin", "c.bin" }, info.Entries.Select(entry => entry.RelativePath));
            Assert.All(info.Entries, entry => Assert.True(entry.CanRead));
            foreach (Stream volume in volumes) volume.Position = 0;
            var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = 16000, MaxSelectedBytes = 10000 });
            var options = new ArchiveMemberReadOptions { IncludeFile = path => path == "b.bin", OperationBudget = budget };
            ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadRar5Volumes(volumes, options));
            Assert.Equal("b.bin", member.RelativePath);
            Assert.Equal(10000, member.Length);
            using var content = new MemoryStream(member.Data, writable: false);
            Assert.Equal("be801ae530226d8453536a8dc89e45f741b969489b2bf455c3aac93e104c72c4", Sha256(content));
            Assert.Equal(16000, budget.Usage.ExpandedBytes);
            Assert.Equal(10000, budget.Usage.SelectedBytes);
        } finally {
            foreach (Stream volume in volumes) volume.Dispose();
        }
    }

    [Theory]
    [InlineData("split-only-header")]
    [InlineData("split-only-table")]
    [InlineData("split-only-literal-code")]
    public void KeepsCodecFramingWhenAPhysicalPartEndsMidField(string fixture) {
        using var first = new MemoryStream(Fixture(fixture + ".part1.rar"), writable: false);
        using var second = new MemoryStream(Fixture(fixture + ".part2.rar"), writable: false);
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadRar5Volumes(new Stream[] { first, second }));
        Assert.Equal(193, member.Length);
        using var content = new MemoryStream(member.Data, writable: false);
        Assert.Equal("84c167a6a5a30d845e4ab0720c6745ee941f8211e64e204b2912ad3ed4769c91", Sha256(content));
    }

    private static string[] SolidSplitPaths() => Enumerable.Range(1, 8)
        .Select(index => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRar5", $"solid-split-crc.part{index:00}.rar"))
        .ToArray();
}
