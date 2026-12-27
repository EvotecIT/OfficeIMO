using System.Buffers.Binary;
using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed partial class ZipVolumePrefixTests {
    private const string LargeSha256 = "4d4e56fe734681b891946a26bdee85d738ba2c2ac8c48d9ec4c6d7e149329aa1";
    private const string LateSha256 = "25534ec8163182716fd13aa5d729ec9caa21f6a9aff3e79b7adbde89f6d52a51";
    private const int PrefixBytes = 193;

    [Fact]
    public void ReadsAClassicSplitPayloadAcrossFiveDisksAndExtractsTheLaterDiskMember() {
        string[] paths = FiveTrueParts("native-classic", "classic");
        long length = paths.Sum(path => new FileInfo(path).Length);

        using var inspection = ArchiveReader.OpenZipVolumes(paths, new ArchiveReaderOptions { MaxInputBytes = length });
        Assert.Equal(ArchiveFormat.Zip, inspection.Format);
        Assert.Equal(paths.Length, inspection.VolumeCount);
        Assert.Equal(length, inspection.InputLength);
        Assert.Equal(new[] { "large.bin", "late.bin" }, inspection.Entries.Select(member => member.RawName));
        Assert.Equal(new[] { 327680L, 6642L }, inspection.Entries.Select(member => member.Length));
        int[] selected = { 1, 0 };
        ArchiveReadPlan plan = inspection.PlanRead(selected);
        Assert.Equal(334322L, plan.SelectedBytes);
        Assert.Equal(selected, plan.Entries.Select(member => member.Ordinal));
        using (ArchiveReadBatch staged = inspection.ReadMembers(selected, plan.SelectedBytes, ArchiveMemberStorage.TemporaryFile)) {
            Assert.Equal(selected, staged.Members.Select(member => member.Entry.Ordinal));
            AssertPayload(staged.Members[0].Content, 6642, LateSha256);
            AssertPayload(staged.Members[1].Content, 327680, LargeSha256);
        }
        Assert.All(inspection.Verify(selected).Members, AssertVerified);

        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { MaxInputBytes = length, IncludeFile = path => path == "late.bin" };
        ArchiveExtractionResult extraction = ArchiveExtractor.ExtractZipVolumes(paths, output.Destination, options);
        Assert.Equal(length, extraction.ResourceUsage.InputBytes);
        Assert.Equal("late.bin", Assert.Single(extraction.Files).RelativePath);
        Assert.False(File.Exists(Path.Combine(output.Destination, "large.bin")));
        using var extracted = File.OpenRead(Path.Combine(output.Destination, "late.bin"));
        AssertPayload(extracted, 6642, LateSha256);
    }

    [Theory]
    [InlineData("native-stream", "stream", "-")]
    [InlineData("descriptor-cross", "paused", "large.bin")]
    public void ResolvesStreamedZip64AndSignedDescriptorSeams(string profile, string file, string memberName) {
        using var inspection = ArchiveReader.OpenZipVolumes(FiveTrueParts(profile, file));
        Assert.Equal(5, inspection.VolumeCount);
        ArchiveEntry member = Assert.Single(inspection.Entries);
        Assert.Equal(memberName, member.RawName);
        Assert.Equal(327680, member.Length);
        AssertVerified(Assert.Single(inspection.Verify().Members));
        using var decoded = inspection.OpenRead(member.Ordinal);
        AssertPayload(decoded, 327680, LargeSha256);
    }

    [Fact]
    public void CountsCompleteCentralRecordsOnBothDisksAndRejectsAnInteriorRecordSeam() {
        using var inspection = ArchiveReader.OpenZipVolumes(CentralParts("native-central"));
        Assert.Equal(3, inspection.VolumeCount);
        Assert.Equal(400, inspection.Entries.Count);
        Assert.Equal(Enumerable.Range(0, 400).Select(index => FormattableString.Invariant($"entry-{index:0000}-") + new string('L', 165)),
            inspection.Entries.Select(member => member.RawName));
        int[] selected = { 399, 0 };
        Assert.All(inspection.Verify(selected).Members, AssertVerified);

        Assert.Throws<OfficeInvalidFileException>(() =>
            ArchiveReader.OpenZipVolumes(CentralParts("central-record-cross-control")));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReadsAbsolutePrefixedZip64WithClassicOrMaskedEndFields(bool masked) {
        byte[] source = File.ReadAllBytes(Fixture("zip64-prefix", "adjusted.zip"));
        if (masked) source.AsSpan(source.Length - 22 + 4, 16).Fill(byte.MaxValue);

        using var input = new MemoryStream(source, writable: false);
        using var inspection = ArchiveReader.Open(input, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes });
        Assert.Equal(1, inspection.VolumeCount);
        ArchiveEntry member = Assert.Single(inspection.Entries);
        AssertVerified(Assert.Single(inspection.Verify().Members));
        using var decoded = inspection.OpenRead(member.Ordinal);
        AssertPayload(decoded, 327680, LargeSha256);

        input.Position = 0;
        var refused = Assert.Throws<OfficeInvalidFileException>(() =>
            ArchiveReader.Open(input, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes - 1 }));
        Assert.Contains("MaxPrefixBytes", refused.Message);
    }

    [Theory]
    [InlineData("bsd-two-relative.zip")]
    [InlineData("bsd-two-relative-masked.zip")]
    [InlineData("relative-plus-invalid-nested-locator.zip")]
    public void ReadsUniformlyRelativeZip64AtItsExactPrefixLimit(string fixture) {
        string path = Fixture("zip64-relative", fixture);
        using var inspection = ArchiveReader.Open(path, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes });
        Assert.Equal(new[] { "audit-member.txt", "second.txt" }, inspection.Entries.Select(member => member.RawName));
        Assert.All(inspection.Verify().Members, AssertVerified);
        using var first = inspection.OpenRead(0);
        using var second = inspection.OpenRead(1);
        AssertPayload(first, 472, "a931fe45a0ce4b9393bb6b45ad4a9f539c55e39e599cbf98ae028f75181cc8bf");
        AssertPayload(second, 329, "ee73f73dd71a16b36cbf2dcbaf473caa8689cbe236f34cb39e133cb09f0fd44a");

        var refused = Assert.Throws<OfficeInvalidFileException>(() =>
            ArchiveReader.Open(path, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes - 1 }));
        Assert.Contains("MaxPrefixBytes", refused.Message);
    }

    [Theory]
    [InlineData("locator-only-absolute.zip")]
    [InlineData("classic-directory-mirror-mismatch.zip")]
    [InlineData("first-member-offset-only-absolute.zip")]
    [InlineData("offsets-count-part-of-prefix.zip")]
    [InlineData("two-terminal-relative-and-absolute.zip")]
    public void RejectsMixedZip64CoordinatesAndConflictingTerminalDirectories(string fixture) {
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(Fixture("zip64-relative", fixture),
            new ArchiveReaderOptions { MaxPrefixBytes = 1024 }));
    }

    [Fact]
    public void ResolvesZip64EntryCountBeforeApplyingTheInventoryLimit() {
        using var stored = File.OpenRead(Fixture("zip64-prefix", "count-mirrors.zip.gz"));
        using var gzip = new System.IO.Compression.GZipStream(stored, System.IO.Compression.CompressionMode.Decompress);
        using var input = new MemoryStream();
        gzip.CopyTo(input);
        input.Position = 0;

        using var inspection = ArchiveReader.Open(input, new ArchiveReaderOptions {
            MaxPrefixBytes = PrefixBytes, MaxEntryCount = 48, MaxMetadataBytes = 4 * 1024 * 1024
        });
        Assert.Equal(48, inspection.Entries.Count);
        Assert.Equal("first-of-forty-eight-files.bin", inspection.Entries[0].RawName);
        AssertVerified(Assert.Single(inspection.Verify(new[] { 0 }).Members));
    }

    [Fact]
    public void ARefusedPrefixNamesTheLargestOne() {
        using var archive = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(archive, ArchiveFormat.Zip)) {
            writer.Add(ArchiveWriteEntry.File("a.txt", new byte[] { 1, 2, 3 }));
            writer.Complete();
        }
        // The prefix holds the end record of an empty ZIP whose comment reaches to the end of the file.
        const int prefix = 193, empty = 32;
        byte[] file = new byte[prefix].Concat(archive.ToArray()).ToArray();
        BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(empty), 0x06054b50U);
        BinaryPrimitives.WriteUInt16LittleEndian(file.AsSpan(empty + 20), checked((ushort)(file.Length - empty - 22)));

        var refused = Assert.ThrowsAny<Exception>(() => ArchiveReader.Open(new MemoryStream(file), new ArchiveReaderOptions { MaxPrefixBytes = 1 }));

        Assert.Contains("has 193 bytes in front of it", refused.Message);
        // Both archives fit under that limit, so the file stays refused, now because it can be read in two ways.
        var ambiguous = Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(file), new ArchiveReaderOptions { MaxPrefixBytes = prefix }));
        Assert.Contains("more than one admissible directory", ambiguous.Message);
    }

    [Fact]
    public void RejectsPrefixedZip64WithARelativeLocatorAndAbsoluteDirectory() {
        byte[] source = File.ReadAllBytes(Fixture("zip64-prefix", "adjusted.zip"));
        Span<byte> locatorOffset = source.AsSpan(source.Length - 22 - 20 + 8, 8);
        ulong absoluteOffset = BinaryPrimitives.ReadUInt64LittleEndian(locatorOffset);
        BinaryPrimitives.WriteUInt64LittleEndian(locatorOffset, absoluteOffset - PrefixBytes);

        using var input = new MemoryStream(source, writable: false);
        Assert.Throws<OfficeInvalidFileException>(() =>
            ArchiveReader.Open(input, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes }));
    }

    [Theory]
    [InlineData("tail-masked.zip")]
    [InlineData("member-offset.zip")]
    [InlineData("member-disk.zip")]
    [InlineData("member-offset-and-disk.zip")]
    public void ResolvesQualifiedZip64OverridesInTrueSplitArchives(string finalDisk) {
        string[] paths = FiveTrueParts("native-stream", "stream");
        paths[paths.Length - 1] = Fixture("zip64-split", finalDisk);
        using var inspection = ArchiveReader.OpenZipVolumes(paths);

        Assert.Equal(5, inspection.VolumeCount);
        ArchiveEntry member = Assert.Single(inspection.Entries);
        AssertVerified(Assert.Single(inspection.Verify().Members));
        using var decoded = inspection.OpenRead(member.Ordinal);
        AssertPayload(decoded, 327680, LargeSha256);
    }

    [Fact]
    public void ResolvesTheZip64MemberOffsetRelativeToItsReplacementDisk() {
        string[] paths = FiveTrueParts("native-classic", "classic");
        paths[paths.Length - 1] = Fixture("zip64-split", "later-member.zip");
        using var inspection = ArchiveReader.OpenZipVolumes(paths);
        ArchiveEntry later = Assert.Single(inspection.Entries, entry => entry.RawName == "late.bin");
        using var decoded = inspection.OpenRead(later.Ordinal);
        AssertPayload(decoded, 6642, LateSha256);

        paths[paths.Length - 1] = Fixture("zip64-split", "later-wrong-disk.zip");
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.OpenZipVolumes(paths));
    }

    [Theory]
    [InlineData("descriptor-32", "descriptor-32")]
    [InlineData("descriptor-64", "descriptor-64-signed")]
    [InlineData("descriptor-64", "descriptor-64-unsigned")]
    public void ReadsQualifiedDescriptorWidthsThroughATrueDiskSeam(string disks, string finalDiskStem) {
        string[] paths = disks == "descriptor-32"
            ? FiveTrueParts("descriptor-cross", "paused")
            : FiveTrueParts("zip64-split", disks);
        paths[3] = Fixture("zip64-split", finalDiskStem + ".z04");
        paths[4] = Fixture("zip64-split", finalDiskStem + ".zip");

        using var inspection = ArchiveReader.OpenZipVolumes(paths);
        ArchiveEntry member = Assert.Single(inspection.Entries);
        AssertVerified(Assert.Single(inspection.Verify().Members));
        using var decoded = inspection.OpenRead(member.Ordinal);
        AssertPayload(decoded, 327680, LargeSha256);
    }

    [Fact]
    public void AOneDiskArchiveCanStartWithTheSplitMarker() {
        using var inspection = ArchiveReader.OpenZipVolumes(new[] { Fixture("native-classic", "small.zip") });
        Assert.Equal(1, inspection.VolumeCount);
        ArchiveEntry member = Assert.Single(inspection.Entries);
        Assert.Equal("late.bin", member.RawName);
        using var decoded = inspection.OpenRead(member.Ordinal);
        AssertPayload(decoded, 6642, LateSha256);
    }

    [Fact]
    public void ByteSlicesUseLogicalOffsetsWithDistinctInspectAndReadPositionContracts() {
        string[] paths = ByteParts();
        var streams = paths.Select(path => new MemoryStream(new byte[] { 0xff }.Concat(File.ReadAllBytes(path)).ToArray())).ToArray();
        try {
            foreach (MemoryStream stream in streams) stream.Position = 1;
            var readOptions = new ArchiveMemberReadOptions { IncludeFile = path => path == "large.bin" };
            ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadZipVolumes(streams, readOptions));
            Assert.Equal("large.bin", member.RelativePath);
            using var decoded = new MemoryStream(member.Data, writable: false);
            AssertPayload(decoded, 327680, LargeSha256);
            Assert.All(streams, stream => {
                Assert.True(stream.CanRead);
                Assert.Equal(stream.Length, stream.Position);
            });
        } finally {
            foreach (MemoryStream stream in streams) stream.Dispose();
        }

        var parts = paths.Select(path => new MemoryStream(File.ReadAllBytes(path)) { Position = 3 }).ToArray();
        try {
            using var inspection = ArchiveReader.OpenZipVolumes(parts);
            Assert.Equal(5, inspection.VolumeCount);
            Assert.Equal(new[] { "large.bin", "late.bin" }, inspection.Entries.Select(member => member.RawName));
            using var copied = new MemoryStream();
            inspection.CopyTo(inspection.Entries[0].Ordinal, copied);
            copied.Position = 0;
            AssertPayload(copied, 327680, LargeSha256);
            Assert.All(parts, part => Assert.Equal(3, part.Position));
        } finally {
            foreach (MemoryStream part in parts) part.Dispose();
        }
    }

    [Fact]
    public void ReorderedByteSlicesWithValidInventoryDoNotPublishPartialOutput() {
        string[] paths = ByteParts();
        (paths[1], paths[2]) = (paths[2], paths[1]);
        using var inspection = ArchiveReader.OpenZipVolumes(paths);
        int first = Assert.Single(inspection.Entries, x => x.RawName == "large.bin").Ordinal;
        int last = Assert.Single(inspection.Entries, x => x.RawName == "late.bin").Ordinal;
        ArchiveVerificationResult proof = inspection.Verify(new[] { last, first });
        AssertVerified(proof.Members[0]);
        Assert.Equal(ArchiveVerificationStatus.Invalid, proof.Members[1].Status);

        using var output = new ArchiveFixtures();
        Assert.Throws<InvalidDataException>(() => ArchiveExtractor.ExtractZipVolumes(paths, output.Destination));
        Assert.False(Directory.Exists(output.Destination));
        Assert.Empty(Directory.GetDirectories(output.Root, ".officeimo-archive-*"));
    }

    [Fact]
    public void RejectsAMissingTrueSplitDiskAndEnforcesTheAggregateInputLimit() {
        string[] paths = FiveTrueParts("native-classic", "classic");
        string[] missing = { paths[0], paths[2], paths[3], paths[4] };
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.OpenZipVolumes(missing));

        using var output = new ArchiveFixtures();
        long length = paths.Sum(path => new FileInfo(path).Length);
        var options = new ArchiveExtractionOptions { MaxInputBytes = length - 1 };
        var error = Assert.Throws<OfficeLimitExceededException>(
            () => ArchiveExtractor.ExtractZipVolumes(paths, output.Destination, options));
        Assert.Equal(nameof(ArchiveExtractionOptions.MaxInputBytes), error.LimitName);
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void IgnoresAnOverLimitEndCandidateWithoutACentralHeader() {
        const uint endSignature = 0x06054b50U;
        const int endLength = 22;
        const int fakeDirectoryLength = 92;
        const int fakeEnd = endLength + fakeDirectoryLength;
        var archive = new byte[fakeEnd + endLength];
        BinaryPrimitives.WriteUInt32LittleEndian(archive.AsSpan(), endSignature);
        BinaryPrimitives.WriteUInt16LittleEndian(archive.AsSpan(20), fakeDirectoryLength + endLength);
        BinaryPrimitives.WriteUInt32LittleEndian(archive.AsSpan(fakeEnd), endSignature);
        BinaryPrimitives.WriteUInt16LittleEndian(archive.AsSpan(fakeEnd + 8), 2);
        BinaryPrimitives.WriteUInt16LittleEndian(archive.AsSpan(fakeEnd + 10), 2);
        BinaryPrimitives.WriteUInt32LittleEndian(archive.AsSpan(fakeEnd + 12), fakeDirectoryLength);
        BinaryPrimitives.WriteUInt32LittleEndian(archive.AsSpan(fakeEnd + 16), endLength);

        var options = new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes, MaxEntryCount = 1 };
        using var source = new MemoryStream(archive, writable: false);
        using var inspection = ArchiveReader.Open(source, options);
        Assert.Equal(ArchiveFormat.Zip, inspection.Format);
        Assert.Empty(inspection.Entries);

        var error = Assert.Throws<OfficeLimitExceededException>(
            () => ArchiveReader.OpenZipVolumes(FiveTrueParts("native-classic", "classic"), options));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryCount), error.LimitName);
    }

    [Theory]
    [InlineData("decoy-prefix.zip")]
    [InlineData("decoy-prefix-adjusted.zip")]
    public void ReadsAnInertPrefixAtTheExactOptInBoundWithEitherOffsetConvention(string file) {
        string path = Fixture("prefix", file);
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(path));
        Assert.Throws<OfficeInvalidFileException>(() =>
            ArchiveReader.Open(path, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes - 1 }));
        using var inspection = ArchiveReader.Open(path, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes });
        Assert.Equal(ArchiveFormat.Zip, inspection.Format);
        Assert.Equal(1, inspection.VolumeCount);
        ArchiveEntry member = Assert.Single(inspection.Entries);
        Assert.Equal("late.bin", member.RawName);
        using var copied = inspection.OpenRead(member.Ordinal);
        AssertPayload(copied, 6642, LateSha256);

        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { MaxPrefixBytes = PrefixBytes };
        ArchiveExtractionResult extraction = ArchiveReader.Extract(path, output.Destination, options);
        Assert.Equal("late.bin", Assert.Single(extraction.Files).RelativePath);
        using var extracted = File.OpenRead(Path.Combine(output.Destination, "late.bin"));
        AssertPayload(extracted, 6642, LateSha256);
    }

    [Theory]
    [InlineData("decoy-prefix.zip")]
    [InlineData("decoy-prefix-adjusted.zip")]
    public void TreatsALocatorShapedCentralCommentAsClassicDirectoryMetadata(string file) {
        byte[] original = File.ReadAllBytes(Fixture("prefix", file));
        const int commentLength = 20;
        const int endRecordLength = 22;
        int originalEnd = original.Length - endRecordLength;
        int directorySize = (int)BinaryPrimitives.ReadUInt32LittleEndian(original.AsSpan(originalEnd + 12));
        int central = originalEnd - directorySize;
        int end = originalEnd + commentLength;
        byte[] withComment = new byte[original.Length + commentLength];
        original.AsSpan(0, originalEnd).CopyTo(withComment);
        original.AsSpan(originalEnd).CopyTo(withComment.AsSpan(end));
        BinaryPrimitives.WriteUInt16LittleEndian(withComment.AsSpan(central + 32), commentLength);
        BinaryPrimitives.WriteUInt32LittleEndian(withComment.AsSpan(originalEnd), 0x07064b50U);
        BinaryPrimitives.WriteUInt32LittleEndian(withComment.AsSpan(end + 12), (uint)(directorySize + commentLength));

        using var source = new MemoryStream(withComment, writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes });
        ArchiveEntry member = Assert.Single(inspection.Entries);
        Assert.Equal("late.bin", member.RawName);
        using var decoded = inspection.OpenRead(member.Ordinal);
        AssertPayload(decoded, 6642, LateSha256);
    }

    [Fact]
    public void AZipPrefixCanContainAnInertRarMarker() {
        byte[] bytes = File.ReadAllBytes(Fixture("prefix", "decoy-prefix.zip"));
        byte[] marker = { (byte)'R', (byte)'a', (byte)'r', (byte)'!', 0x1a, 0x07, 0 };
        marker.CopyTo(bytes, 80);

        using var source = new MemoryStream(bytes, writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes });
        Assert.Equal(ArchiveFormat.Zip, inspection.Format);
        AssertVerified(Assert.Single(inspection.Verify().Members));

        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadZip(bytes, new ArchiveMemberReadOptions { MaxPrefixBytes = PrefixBytes }));
        Assert.Equal("late.bin", member.RelativePath);
        using var decoded = new MemoryStream(member.Data, writable: false);
        AssertPayload(decoded, 6642, LateSha256);
    }

    [Fact]
    public void ReadsAnEmptyClassicZipAfterAnInertPrefixEndingInAMalformedLocator() {
        byte[] sourcePrefix = File.ReadAllBytes(Fixture("prefix", "decoy-prefix.zip"));
        const int end = PrefixBytes + 20;
        var empty = new byte[end + 22];
        sourcePrefix.AsSpan(0, PrefixBytes).CopyTo(empty);
        BinaryPrimitives.WriteUInt32LittleEndian(empty.AsSpan(PrefixBytes), 0x07064b50U);
        BinaryPrimitives.WriteUInt32LittleEndian(empty.AsSpan(end), 0x06054b50U);

        using var source = new MemoryStream(empty, writable: false);
        using var inspection = ArchiveReader.Open(source, new ArchiveReaderOptions { MaxPrefixBytes = end });
        Assert.Equal(ArchiveFormat.Zip, inspection.Format);
        Assert.Empty(inspection.Entries);
    }

    [Theory]
    [InlineData("invalid-decoy-in-comment.zip")]
    [InlineData("maximum-comment.zip")]
    public void FindsTheUniqueValidEndingWithAFalseCandidateOrMaximumComment(string file) {
        using var inspection = ArchiveReader.Open(Fixture("prefix", file), new ArchiveReaderOptions { MaxPrefixBytes = 4096 });
        ArchiveEntry member = Assert.Single(inspection.Entries);
        Assert.Equal("late.bin", member.RawName);
        using var decoded = inspection.OpenRead(member.Ordinal);
        AssertPayload(decoded, 6642, LateSha256);
    }

    [Theory]
    [InlineData("ambiguous-decoy-in-comment.zip")]
    [InlineData("decoy-prefix-mixed.zip")]
    public void RejectsAmbiguousEndingsAndMixedPrefixOffsets(string file) {
        string path = Fixture("prefix", file);
        var options = new ArchiveReaderOptions { MaxPrefixBytes = 4096 };
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(path, options));
    }

    [Fact]
    public void RejectsOffsetsThatCountOnlyPartOfThePrefix() {
        byte[] sourceBytes = File.ReadAllBytes(Fixture("prefix", "decoy-prefix.zip"));
        int end = sourceBytes.Length - 22;
        int central = end - (int)BinaryPrimitives.ReadUInt32LittleEndian(sourceBytes.AsSpan(end + 12));
        uint declared = BinaryPrimitives.ReadUInt32LittleEndian(sourceBytes.AsSpan(end + 16));
        const uint partOfPrefix = 4;
        BinaryPrimitives.WriteUInt32LittleEndian(sourceBytes.AsSpan(end + 16), declared + partOfPrefix);
        BinaryPrimitives.WriteUInt32LittleEndian(sourceBytes.AsSpan(central + 42), partOfPrefix);

        using var source = new MemoryStream(sourceBytes, writable: false);
        var options = new ArchiveReaderOptions { MaxPrefixBytes = PrefixBytes };
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(source, options));
    }

    [Theory]
    [InlineData("IndependentZipDeflate64", "descriptor-classic-signed.zip")]
    [InlineData("IndependentLzmaContainers", "Descriptors/lzma-eos-offset64-wide-signed.zip")]
    [InlineData("IndependentZipXz", "native-stream-utf8.zip")]
    public void StrictCodecDescriptorsMustReachTheNextPhysicalRecord(string folder, string file) {
        byte[] original = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", folder, file));
        using var originalStream = new MemoryStream(original, writable: false);
        using var control = ArchiveReader.OpenZipVolumes(new[] { originalStream });
        AssertVerified(Assert.Single(control.Verify().Members));

        int end = original.Length - 22;
        int central = (int)BinaryPrimitives.ReadUInt32LittleEndian(original.AsSpan(end + 16));
        var withGap = new byte[original.Length + 1];
        original.AsSpan(0, central).CopyTo(withGap);
        original.AsSpan(central).CopyTo(withGap.AsSpan(central + 1));
        BinaryPrimitives.WriteUInt32LittleEndian(withGap.AsSpan(end + 1 + 16), (uint)(central + 1));

        using var source = new MemoryStream(withGap, writable: false);
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.OpenZipVolumes(new[] { source }));
    }

    private static string[] FiveTrueParts(string profile, string name) =>
        new[] { ".z01", ".z02", ".z03", ".z04", ".zip" }.Select(suffix => Fixture(profile, name + suffix)).ToArray();

    private static string[] CentralParts(string profile) =>
        new[] { "central.z01", "central.z02", "central.zip" }.Select(name => Fixture(profile, name)).ToArray();

    private static string[] ByteParts() =>
        new[] { ".001", ".002", ".003", ".004", ".005" }.Select(suffix => Fixture("native-byte", "bytes.zip" + suffix)).ToArray();

    private static string Fixture(string profile, string name) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentZipVolumePrefix", profile, name);

    private static void AssertVerified(ArchiveMemberVerification member) {
        Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, member.IntegrityChecks);
    }

    private static void AssertPayload(Stream content, long size, string expectedHash) {
        Assert.Equal(size, content.Length);
        using SHA256 sha = SHA256.Create();
        Assert.Equal(expectedHash, BitConverter.ToString(sha.ComputeHash(content)).Replace("-", string.Empty).ToLowerInvariant());
    }
}
