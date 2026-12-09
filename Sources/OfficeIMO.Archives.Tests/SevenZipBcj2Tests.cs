using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipBcj2Tests {
    [Theory]
    [InlineData("terminal-permuted-packed-crcs.7z", "isolated-call-vendor.bin")]
    [InlineData("terminal-properties-empty.7z", "isolated-call-vendor.bin")]
    [InlineData("graph-all-copy.7z", "graph-all-lzma.bin")]
    [InlineData("graph-all-lzma.7z", "graph-all-lzma.bin")]
    [InlineData("graph-main-only-lzma2.7z", "graph-all-lzma.bin")]
    [InlineData("graph-service-only-lzma2.7z", "graph-all-lzma.bin")]
    [InlineData("all-call-contexts.7z", "all-call-contexts.bin")]
    [InlineData("independent-decoder-context-wrap.7z", "decoder-context-wrap.bin")]
    [InlineData("tail-last-main-converted-vendor.7z", "tail-last-main-converted-vendor.bin")]
    [InlineData("tail-jcc-vendor.7z", "tail-jcc-vendor.bin")]
    public void ReadsDeclaredLanesAndReconstructsOriginalBytes(string archive, string source) {
        byte[] wire = Fixture(archive);
        byte[] expected = Fixture(source);
        var options = new ArchiveMemberReadOptions { MaxEntryCount = 1 };
        using var stream = new MemoryStream(wire, writable: false);

        var entry = Assert.Single(ArchiveFormatReader.ListSevenZip(stream, options));
        Assert.Equal(ArchiveCompression.Bcj2, entry.Compression);
        Assert.Equal(expected, Assert.Single(ArchiveFormatReader.ReadSevenZip(wire, options)).Data);
    }

    [Fact]
    public void SelectedSolidMemberContinuesAnOperandFromItsUnselectedSibling() {
        byte[] expected = Fixture("graph-all-lzma.bin");
        using var stream = new MemoryStream(Fixture("solid-split-3.7z"), writable: false);
        using var inspection = ArchiveInspector.Open(stream);
        var selected = Assert.Single(inspection.Entries, entry => entry.RawName == "b.bin");
        using var destination = new MemoryStream();

        inspection.CopyTo(selected.Ordinal, destination);

        Assert.Equal(expected.Skip(3).ToArray(), destination.ToArray());
        Assert.Equal(expected.Length, inspection.ResourceUsage.ExpandedBytes);
        Assert.Equal(expected.Length - 3, inspection.ResourceUsage.SelectedBytes);
    }

    [Fact]
    public void ReportsTheDerivedPackedStreamCeilingSeparatelyFromTheEntryLimit() {
        using var stream = new MemoryStream(Fixture("separate-folder-reset.7z"), writable: false);

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveFormatReader.ListSevenZip(stream, new ArchiveMemberReadOptions { MaxEntryCount = 1 }));

        Assert.Equal("7z packed stream count", error.LimitName);
        Assert.Equal(4, error.Maximum);
    }

    [Theory]
    // 7-Zip 26.06 verifies both standalone folders. They have six main bytes, five service
    // bytes, empty CALL and JUMP lanes, and no decoded checksum. Only the first checks main.
    [InlineData(true, "N3q8ryccAARysCsTCwAAAAAAAABFAAAAAAAAAAoOy7CQkJCQkJAAAAAAAAEEBgAECQYAAAUKAJD60L+8HfcixgAHCwEAARQDAwEbBAEAAQIDDAYACAAABQEREwBkAGEAdABhAC4AYgBpAG4AAAAAAA==")]
    [InlineData(false, "N3q8ryccAAQ3aoazCwAAAAAAAABBAAAAAAAAAGJRnzyQkJCQkJAAAAAAAAEEBgAECQYAAAUKABAd9yLGAAcLAQABFAMDARsEAQABAgMMBgAIAAAFARETAGQAYQB0AGEALgBiAGkAbgAAAAAA")]
    public void OnlyNonemptyPackedLanesNeedChecksumsForCompleteCoverage(bool checkMain, string archive) {
        using var stream = new MemoryStream(Convert.FromBase64String(archive), writable: false);
        using var inspection = ArchiveInspector.Open(stream);

        var verification = Assert.Single(inspection.Verify().Members);

        Assert.Equal(ArchiveVerificationStatus.Verified, verification.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | (checkMain ? ArchiveIntegrityChecks.Checksum : ArchiveIntegrityChecks.None),
            verification.IntegrityChecks);
    }

    [Fact]
    public void StartsFreshAtTheNextFolderAndConsumesItsOwnPhysicalLanes() {
        byte[] expected = {
            0xe8, 0, 0, 0, 0, 0, 0xe8, 0x51, 0x51, 0x51, 0x51, 0,
            0xe8, 0, 0, 0, 0, 0, 0xe8, 0x51, 0x51, 0x51, 0x51, 0x90
        };

        var members = ArchiveFormatReader.ReadSevenZip(Fixture("separate-folder-reset.7z"));

        Assert.Equal(2, members.Count);
        Assert.All(members, member => Assert.Equal(expected, member.Data));
    }

    [Fact]
    public void UnselectedSiblingChecksumFailureLeavesCallerDestinationUntouched() {
        using var stream = new MemoryStream(Fixture("solid-split-3-bad-second-crc.7z"), writable: false);
        using var inspection = ArchiveInspector.Open(stream);
        var selected = Assert.Single(inspection.Entries, entry => entry.RawName == "a.bin");
        using var destination = new MemoryStream();
        destination.WriteByte(0x71);

        var error = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(selected.Ordinal, destination));

        Assert.Contains("member checksum", error.Message);
        Assert.Equal(new byte[] { 0x71 }, destination.ToArray());
    }

    [Theory]
    [InlineData("terminal-duplicate-index.7z", "packed input index")]
    [InlineData("terminal-call-side-length-five.7z", "complete operands")]
    [InlineData("terminal-call-side-wrong-lane.7z", "four-byte word")]
    [InlineData("terminal-declared-size-inside-target.7z", "declared folder size")]
    [InlineData("terminal-code-all-ones.7z", "initial service code")]
    [InlineData("tail-jcc-omit-terminal-symbol.7z", "lane 3 ended early")]
    [InlineData("independent-nonzero-terminal.7z", "terminal service code")]
    [InlineData("independent-extra-service.7z", "lane 3 has unused bytes")]
    [InlineData("terminal-permuted-bad-packed-crc.7z", "packed stream checksum")]
    public void RejectsCorruptionAtTheDeclaredLaneBoundary(string archive, string diagnostic) {
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ReadSevenZip(Fixture(archive)));

        Assert.Contains(diagnostic, error.Message);
    }

    [Fact]
    public void DeclinesNonemptyBcj2PropertiesDuringInventory() {
        using var stream = new MemoryStream(Fixture("terminal-properties-four-zero.7z"), writable: false);

        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ListSevenZip(stream));
    }

    [Fact]
    public void BoundsTheUpstreamHistoryBeforeChargingFolderExpansion() {
        using var stream = new MemoryStream(Fixture("graph-all-lzma.7z"), writable: false);
        using var inspection = ArchiveInspector.Open(stream, new ArchiveInspectionOptions { MaxWindowBytes = 10 });
        var entry = Assert.Single(inspection.Entries);

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.OpenRead(entry.Ordinal));

        Assert.Equal(nameof(ArchiveInspectionOptions.MaxWindowBytes), error.LimitName);
        Assert.Equal(0, inspection.ResourceUsage.ExpandedBytes);
    }

    [Fact]
    public void AdmitsLaneAndMemberSpillsTogetherBeforeCopyTo() {
        using var stream = new MemoryStream(Fixture("native-main-lzma2-spill.7z"), writable: false);
        using var inspection = ArchiveInspector.Open(stream,
            new ArchiveInspectionOptions { MaxTemporaryBytes = 12L * 1024 * 1024 });
        var entry = Assert.Single(inspection.Entries);
        Assert.Equal(9L * 1024 * 1024, entry.Length);
        using var destination = new MemoryStream();

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => inspection.CopyTo(entry.Ordinal, destination));

        Assert.Equal(nameof(ArchiveInspectionOptions.MaxTemporaryBytes), error.LimitName);
        Assert.Equal(0, inspection.ResourceUsage.ExpandedBytes);
        Assert.Equal(0, destination.Length);
    }

    [Fact]
    public void StagedReadAdmitsTheBatchAndBcj2SpillTogether() {
        const long size = 9L * 1024 * 1024;
        byte[] archive = Fixture("native-main-lzma2-spill.7z");
        using var tooSmallSource = new MemoryStream(archive, writable: false);
        using var tooSmall = ArchiveInspector.Open(tooSmallSource,
            new ArchiveInspectionOptions { MaxTemporaryBytes = 2 * size - 1 });
        int[] selection = { Assert.Single(tooSmall.Entries).Ordinal };
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => {
            using var batch = tooSmall.ReadMembersToTemporaryStorage(selection, size);
        });
        Assert.Equal(nameof(ArchiveInspectionOptions.MaxTemporaryBytes), error.LimitName);
        Assert.Equal(0, tooSmall.ResourceUsage.SelectedBytes);
        Assert.Equal(0, tooSmall.ResourceUsage.ExpandedBytes);

        using var exactSource = new MemoryStream(archive, writable: false);
        using var exact = ArchiveInspector.Open(exactSource,
            new ArchiveInspectionOptions { MaxTemporaryBytes = 2 * size });
        using ArchiveReadBatch result = exact.ReadMembersToTemporaryStorage(selection, size);
        var member = Assert.Single(result.Members);
        using SHA256 sha256 = SHA256.Create();
        Assert.Equal(size, member.Content.Length);
        Assert.Equal(Convert.FromBase64String("Zrck8nfMQtSKx7IQ4IKM0KB9P63Wb+ykO9KLeGQ6S8M="), sha256.ComputeHash(member.Content));
        Assert.Equal(size, exact.ResourceUsage.SelectedBytes);
        Assert.Equal(size, exact.ResourceUsage.ExpandedBytes);
    }

    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 3)]
    public void StagedDiskLimitTracksTheHighestWrittenExtentInFolderOrder(bool spillLast, int peakMembers) {
        const long size = 9L * 1024 * 1024;
        byte[] archive = Fixture("native-spill-then-lzma2.7z");
        using var tooSmallSource = new MemoryStream(archive, writable: false);
        using var tooSmall = ArchiveInspector.Open(tooSmallSource,
            new ArchiveInspectionOptions { MaxTemporaryBytes = peakMembers * size - 1 });
        int spill = tooSmall.Entries.Single(entry => entry.RawName == "large.bin").Ordinal;
        int later = tooSmall.Entries.Single(entry => entry.RawName == "later.bin").Ordinal;
        int[] selection = spillLast ? new[] { later, spill } : new[] { spill, later };
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => {
            using var batch = tooSmall.ReadMembersToTemporaryStorage(selection, 2 * size);
        });
        Assert.Equal(nameof(ArchiveInspectionOptions.MaxTemporaryBytes), error.LimitName);
        Assert.Equal(0, tooSmall.ResourceUsage.SelectedBytes);
        Assert.Equal(0, tooSmall.ResourceUsage.ExpandedBytes);

        using var exactSource = new MemoryStream(archive, writable: false);
        using var exact = ArchiveInspector.Open(exactSource,
            new ArchiveInspectionOptions { MaxTemporaryBytes = peakMembers * size });
        using ArchiveReadBatch result = exact.ReadMembersToTemporaryStorage(selection, 2 * size);
        Assert.Equal(selection, result.Members.Select(member => member.Entry.Ordinal));
        using SHA256 sha256 = SHA256.Create();
        foreach (var member in result.Members) {
            Assert.Equal(size, member.Content.Length);
            string expected = member.Entry.Ordinal == spill
                ? "Zrck8nfMQtSKx7IQ4IKM0KB9P63Wb+ykO9KLeGQ6S8M="
                : "lrj0JxtzVQDZxpX+2jx3gsqUXVgbF3sagxhWe0bc9Qs=";
            Assert.Equal(Convert.FromBase64String(expected), sha256.ComputeHash(member.Content));
        }
    }

    [Fact]
    public void ReconstructsBothSolidFilesWithinOneFolderExpansion() {
        byte[] expected = Fixture("graph-all-lzma.bin");
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { MaxExpandedBytes = expected.Length };

        var extraction = ArchiveExtractor.Extract(output.Package(Fixture("solid-split-3.7z")), output.Destination, options);

        Assert.Equal(2, extraction.Files.Count);
        Assert.Equal(expected.Take(3).ToArray(), File.ReadAllBytes(Path.Combine(output.Destination, "a.bin")));
        Assert.Equal(expected.Skip(3).ToArray(), File.ReadAllBytes(Path.Combine(output.Destination, "b.bin")));
        Assert.Equal(expected.Length, extraction.ResourceUsage.ExpandedBytes);
        Assert.Equal(expected.Length, extraction.ResourceUsage.SelectedBytes);
    }

    [Fact]
    public void ReadsAStandaloneSpillWithinTheExactTemporaryLimit() {
        const long size = 9L * 1024 * 1024;
        using var stream = new MemoryStream(Fixture("native-main-lzma2-spill.7z"), writable: false);
        using var inspection = ArchiveInspector.Open(stream,
            new ArchiveInspectionOptions { MaxTemporaryBytes = size, MaxExpandedBytes = size });
        using Stream decoded = inspection.OpenRead(Assert.Single(inspection.Entries).Ordinal);
        using SHA256 sha256 = SHA256.Create();

        Assert.Equal(size, decoded.Length);
        Assert.Equal(Convert.FromBase64String("Zrck8nfMQtSKx7IQ4IKM0KB9P63Wb+ykO9KLeGQ6S8M="), sha256.ComputeHash(decoded));
        Assert.Equal(size, inspection.ResourceUsage.ExpandedBytes);
    }

    [Fact]
    public void ChargesUpstreamDecoderWorkBeyondTheBcj2Scan() {
        var options = new ArchiveMemberReadOptions { MaxDecompressionWorkBytes = 32 * 1024 };

        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveFormatReader.ReadSevenZip(Fixture("graph-main-only-lzma2.7z"), options));

        Assert.Equal(nameof(ArchiveMemberReadOptions.MaxDecompressionWorkBytes), error.LimitName);
    }

    private static byte[] Fixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipBcj2", name));
}