using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyCompressedSplitTests {
    private const int FirstLength = 41_332;
    private const int SecondLength = 50_364;
    private const int TailLength = 649;
    private const string FirstHash = "2e2c96b71443083c0b5b4bbf656ab91c7e9ca2ad28e764589c482bbf30320b81";
    private const string SecondHash = "9615b562e837ade81afc9604c8a2ccdc56b72cf30e50f1a99412391903b56cb1";
    private const string TailHash = "8488c89ae70a191874a63169b4fa790c7b1b589434ab268c48007be55f5ddbfe";
    private const string ResetHash = "d30a153da5ef31478f536ec9dbe1182fd5ad1d9dd6376199aaba9cbf31eff2ff";

    [Theory]
    [InlineData("native-new", 6)]
    [InlineData("native-old", 4)]
    public void ReadsAndVerifiesLogicalCompressedMembersInTheRequestedOrder(string fixture, int volumeCount) {
        string[] paths = fixture == "native-new" ? NewVolumePaths() : OldVolumePaths();
        var options = new ArchiveReaderOptions { MaxEntryCount = 3 };
        using var inspection = ArchiveReader.Open(paths, options);
        Assert.Equal(ArchiveFormat.RarLegacy, inspection.Format);
        Assert.Equal(volumeCount, inspection.VolumeCount);
        Assert.Equal(new[] { "A-FIRST.BIN", "B-SECOND.BIN", "C-TAIL.BIN" }, inspection.Entries.Select(entry => entry.RawName));
        Assert.All(inspection.Entries, entry => Assert.Equal(ArchiveCompression.RarLegacy, entry.Compression));
        int[] ordinals = { 1, 0, 2 };
        const long selectedBytes = FirstLength + SecondLength + TailLength;

        ArchiveReadPlan plan = inspection.PlanRead(ordinals);

        Assert.Equal(ordinals, plan.Entries.Select(entry => entry.Ordinal));
        Assert.Equal(selectedBytes, plan.SelectedBytes);
        Assert.Equal(selectedBytes, plan.DecodedBytes);
        Assert.Equal(21_209 + 25_758 + 64, plan.CompressedPayloadBytes);

        using var batch = inspection.ReadMembers(ordinals, selectedBytes);

        Assert.Equal(selectedBytes, batch.SelectedBytes);
        Assert.Equal(selectedBytes, batch.DecodedBytes);
        Assert.Collection(batch.Members,
            member => AssertContent(member, "B-SECOND.BIN", SecondLength, SecondHash),
            member => AssertContent(member, "A-FIRST.BIN", FirstLength, FirstHash),
            member => AssertContent(member, "C-TAIL.BIN", TailLength, TailHash));
        ArchiveVerificationResult report = inspection.Verify(ordinals);
        Assert.Equal(ordinals, report.Members.Select(member => member.Entry.Ordinal));
        Assert.All(report.Members, member => {
            Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
            Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, member.IntegrityChecks);
        });
    }

    [Fact]
    public void ReadsForwardOnlyVolumesAcrossSeamsAndChargesSeparateChecksumWork() {
        // The first table ends at bit 289. Both intermediate parts (2 + 568 bytes) still need a packed CRC,
        // including the bytes the decoder can skip after caching that table. Footer offsets exclude the footers.
        const long packedBytes = 21_209;
        const long decoderWork = packedBytes - 289 / 8 + FirstLength;
        const long packedChecksumWork = 2 + 568;
        const long footerWork = 65 + 631 + 20_702;
        const long refreshedTableWork = 20 + 299 + 60 + 17 + 28;
        string[] paths = AuthoredVolumePaths("authored-initial-and-match-seams");
        using var first = new ForwardOnlyVolume(File.ReadAllBytes(paths[0]));
        using var second = new ForwardOnlyVolume(File.ReadAllBytes(paths[1]));
        using var last = new ForwardOnlyVolume(File.ReadAllBytes(paths[2]));
        Stream[] volumes = { first, second, last };
        using var inspection = ArchiveReader.OpenRarLegacyVolumes(volumes);
        int[] ordinals = { 0 };
        long workBefore = inspection.DecompressionWorkBytes;
        ArchiveReadPlan plan = inspection.PlanRead(ordinals);
        Assert.Equal(packedBytes, plan.CompressedPayloadBytes);
        Assert.Equal(decoderWork + packedChecksumWork + footerWork, plan.DecompressionWorkBytes);

        using var batch = inspection.ReadMembers(ordinals, FirstLength);

        AssertContent(Assert.Single(batch.Members), "A-FIRST.BIN", FirstLength, FirstHash);
        long actualWork = plan.DecompressionWorkBytes + refreshedTableWork;
        Assert.Equal(actualWork, batch.DecompressionWorkBytes);
        Assert.Equal(actualWork, inspection.DecompressionWorkBytes - workBefore);
        Assert.Equal(decoderWork + packedChecksumWork, inspection.PlanRead(ordinals).DecompressionWorkBytes);
        Assert.All(volumes, volume => Assert.Equal(-1, volume.ReadByte()));
    }

    [Fact]
    public void PreservesRetainedTableStateAcrossATwoByteMiddleVolume() {
        const int length = 1_039;
        string[] paths = AuthoredVolumePaths("authored-retained-table-seam");
        using var inspection = ArchiveReader.Open(paths);

        using var batch = inspection.ReadMembers(new[] { 0 }, length);

        AssertContent(Assert.Single(batch.Members), "PAYLOAD.BIN", length,
            "b50ebb549377980a4e1ec2434194aeb675a084911e83ae69123ff64663fc6df0");
    }

    [Fact]
    public void RecheckedPackedBytesStillRequireDecodedIntegrityAndAllowIndependentExtraction() {
        string[] paths = WithSecondVolumeControl("damaged-part-rechecked");
        using var inspection = ArchiveReader.Open(paths);

        Assert.All(inspection.Entries, entry => Assert.True(entry.CanRead));
        ArchiveVerificationResult report = inspection.Verify(new[] { 2, 0, 1 });
        Assert.Equal(new[] { "C-TAIL.BIN", "A-FIRST.BIN", "B-SECOND.BIN" }, report.Members.Select(member => member.Entry.RawName));
        Assert.Equal(new[] { ArchiveVerificationStatus.Verified, ArchiveVerificationStatus.Invalid, ArchiveVerificationStatus.Verified },
            report.Members.Select(member => member.Status));
        Assert.Equal("ARCHIVE_INTEGRITY", report.Members[1].Code);

        using var output = new ArchiveFixtures();
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(paths, output.Destination));
        Assert.False(Directory.Exists(output.Destination));
        Assert.Empty(Directory.EnumerateFileSystemEntries(output.Root));

        ArchiveExtractionResult extraction = ArchiveReader.Extract(paths, output.Destination,
            new ArchiveExtractionOptions { IncludeFile = path => path == "C-TAIL.BIN" });
        Assert.Equal("C-TAIL.BIN", Assert.Single(extraction.Files).RelativePath);
        using var tail = File.OpenRead(Path.Combine(output.Destination, "C-TAIL.BIN"));
        Assert.Equal(TailLength, tail.Length);
        Assert.Equal(TailHash, Digest(tail));
    }

    [Fact]
    public void RejectsWrongInterimPackedChecksumWithIntactDecodedPayload() {
        string[] paths = WithSecondVolumeControl("wrong-interim-crc");
        using var inspection = ArchiveReader.Open(paths);
        using var destination = new MemoryStream();
        destination.WriteByte(0x71);

        var failure = Assert.Throws<OfficeInvalidFileException>(() => inspection.CopyTo(0, destination));

        Assert.Contains("part checksum", failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(new byte[] { 0x71 }, destination.ToArray());
    }

    [Fact]
    public void RejectsAReorderedPhysicalVolumeSequenceWithoutPathNames() {
        var volumes = new List<Stream>();
        try {
            foreach (string path in NewVolumePaths()) volumes.Add(File.OpenRead(path));
            (volumes[1], volumes[2]) = (volumes[2], volumes[1]);

            var failure = Assert.Throws<OfficeInvalidFileException>(() => {
                using var inspection = ArchiveReader.OpenRarLegacyVolumes(volumes);
            });

            Assert.Contains("volume number", failure.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            foreach (Stream volume in volumes) volume.Dispose();
        }
    }

    [Fact]
    public void ReadsASelectedSolidMatchAcrossPhysicalPartsAndChargesItsUnselectedHistory() {
        const int selectedBytes = 7 + 41;
        const int decodedBytes = 23 + selectedBytes;
        const int packedBytes = 173 + 9 + 186;
        // The starts of A and C cache 1189 table bits each. B starts in A's table and reads its entire packed body.
        const int decoderWork = packedBytes - 2 * (1189 / 8) + decodedBytes;
        const int intermediateChecksums = 172 + 1;
        const int volumeChecksums = 235 + 107 + 299;
        const int expectedWork = decoderWork + intermediateChecksums + volumeChecksums;
        string[] paths = AuthoredVolumePaths(Path.Combine("combined", "last-byte-history"));
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits {
            MaxSelectedBytes = selectedBytes,
            MaxExpandedBytes = decodedBytes
        });
        using var inspection = ArchiveReader.Open(paths,
            new ArchiveReaderOptions { OperationBudget = budget });
        int[] ordinals = { 2, 1 };
        long workBefore = budget.Usage.DecompressionWorkBytes;

        ArchiveReadPlan plan = inspection.PlanRead(ordinals);

        Assert.Equal(ordinals, plan.Entries.Select(entry => entry.Ordinal));
        Assert.Equal(selectedBytes, plan.SelectedBytes);
        Assert.Equal(decodedBytes, plan.DecodedBytes);
        Assert.Equal(packedBytes, plan.CompressedPayloadBytes);
        Assert.Equal(expectedWork, plan.DecompressionWorkBytes);

        using var batch = inspection.ReadMembers(ordinals, selectedBytes);

        Assert.Equal(decodedBytes, batch.DecodedBytes);
        Assert.Equal(selectedBytes, budget.Usage.SelectedBytes);
        Assert.Equal(decodedBytes, budget.Usage.ExpandedBytes);
        Assert.Equal(expectedWork, batch.DecompressionWorkBytes);
        Assert.Equal(expectedWork, budget.Usage.DecompressionWorkBytes - workBefore);
        Assert.Collection(batch.Members,
            member => AssertContent(member, "C-RESET.BIN", 41, ResetHash),
            member => AssertContent(member, "B-NEXT.BIN", 7, "533cd3ab24e230d8a28fee9e31e8f547e718979158846fde84dd007fbce476e3"));
    }

    [Theory]
    [InlineData("changed-history-rechecked", ArchiveVerificationStatus.Verified)]
    [InlineData("predecessor-crc-contradiction", ArchiveVerificationStatus.Invalid)]
    public void RejectsSolidOutputWithFailedHistoryAndStillReadsTheResetGroup(string control, ArchiveVerificationStatus predecessorStatus) {
        string[] paths = AuthoredVolumePaths(Path.Combine("combined", "last-byte-history"));
        string directory = Path.Combine("combined", "controls", control);
        if (control == "changed-history-rechecked") paths[0] = Fixture(directory, "set.part1.rar");
        paths[1] = Fixture(directory, "set.part2.rar");
        using var inspection = ArchiveReader.Open(paths);

        ArchiveVerificationResult report = inspection.Verify(new[] { 1, 0, 2 });

        Assert.Equal(new[] { "B-NEXT.BIN", "A-FIRST.BIN", "C-RESET.BIN" }, report.Members.Select(member => member.Entry.RawName));
        Assert.Equal(new[] { ArchiveVerificationStatus.Invalid, predecessorStatus, ArchiveVerificationStatus.Verified },
            report.Members.Select(member => member.Status));
        Assert.Equal("ARCHIVE_INTEGRITY", report.Members[0].Code);
        Assert.Contains("checksum", report.Members[0].Message!, StringComparison.OrdinalIgnoreCase);
        using var destination = new MemoryStream();
        destination.WriteByte(0x71);
        Assert.Throws<OfficeInvalidFileException>(() => inspection.CopyTo(1, destination));
        Assert.Equal(new byte[] { 0x71 }, destination.ToArray());
        using var reset = inspection.OpenRead(2);
        Assert.Equal(ResetHash, Digest(reset));
    }

    [Fact]
    public void ExtractsSelectedOldNameSolidMembersAcrossBothTableTransitions() {
        string[] paths = OldVolumePaths(Path.Combine("combined", "native-old"));
        using var output = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions { IncludeFile = path => path is "B-SECOND.BIN" or "C-TAIL.BIN" };

        ArchiveExtractionResult result = ArchiveReader.Extract(paths, output.Destination, options);

        Assert.Equal(new[] { "B-SECOND.BIN", "C-TAIL.BIN" }, result.Files.Select(member => member.RelativePath));
        Assert.Equal(SecondLength + TailLength, result.TotalBytes);
        Assert.False(File.Exists(Path.Combine(output.Destination, "A-FIRST.BIN")));
        using var second = File.OpenRead(Path.Combine(output.Destination, "B-SECOND.BIN"));
        using var tail = File.OpenRead(Path.Combine(output.Destination, "C-TAIL.BIN"));
        Assert.Equal(SecondHash, Digest(second));
        Assert.Equal(TailHash, Digest(tail));
    }

    private static void AssertContent(ArchiveReadMember member, string name, int length, string hash) {
        Assert.Equal(name, member.Entry.RawName);
        Assert.Equal(length, member.Content.Length);
        Assert.Equal(hash, Digest(member.Content));
    }

    private static string Digest(Stream source) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(source)).Replace("-", "").ToLowerInvariant();
    }

    [Fact]
    public void ReadsCompleteMembersOnEitherSideOfAVolumeBoundary() {
        // Unchanged compressed records from native-mixed.rar, reframed with volume headers and end blocks.
        using var inspection = ArchiveReader.Open(new[] { Fixture("seam", "set.part1.rar"), Fixture("seam", "set.part2.rar") });
        Assert.Equal(new[] { "A-FIRST.BIN", "C-SECOND.BIN" }, inspection.Entries.Select(entry => entry.RawName));
        Assert.All(inspection.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
    }

    private static string[] NewVolumePaths() => Enumerable.Range(1, 6).Select(part => Fixture("native-new", $"set.part0{part}.rar")).ToArray();

    private static string[] OldVolumePaths(string directory = "native-old") => new[] { "set.rar", "set.r00", "set.r01", "set.r02" }
        .Select(name => Fixture(directory, name)).ToArray();

    private static string[] AuthoredVolumePaths(string directory) => Enumerable.Range(1, 3).Select(part => Fixture(directory, $"set.part{part}.rar")).ToArray();

    private static string[] WithSecondVolumeControl(string control) {
        string[] paths = NewVolumePaths();
        paths[1] = Fixture(Path.Combine("controls", control), "set.part02.rar");
        return paths;
    }

    private static string Fixture(string directory, string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures",
        "IndependentRarLegacy", "split-compressed-v29", directory, name);

    private sealed class ForwardOnlyVolume(byte[] bytes) : MemoryStream(bytes, writable: false) {
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    }
}
