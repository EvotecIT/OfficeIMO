using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyArchiveTests {
    private const string FullHash = "3198d9143bc8deede4df4fd034d55db0dd6c6dc11fe96303b77c50250a536b66";
    private const string SecondHash = "e08cffd7a015ccf0586157a37536c5aebad1a6696238aa4baac41dfd1cb9472d";

    [Fact]
    public void ReadsAStandaloneStoredArchiveEndingAtExactEof() {
        using var source = File.OpenRead(Fixture("stored-290.rar"));
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadRarLegacy(source));
        Assert.Equal("FULL.BIN", member.RelativePath);
        Assert.Equal(105600, member.Data.Length);
        Assert.Equal(FullHash, Hash(member.Data));
    }

    [Fact]
    public void RestoresOnlyAuthoredExecuteBitsWhenRequested() {
        string archive = Fixture("executable-624.rar");
        using var defaults = new ArchiveFixtures();
        using var restored = new ArchiveFixtures();
        ArchiveReader.Extract(archive, defaults.Destination);
        ArchiveReader.Extract(archive, restored.Destination, new ArchiveExtractionOptions { UnixPermissions = ArchiveExtractionPermission.Execute });
        string original = Path.Combine(defaults.Destination, "MODE.BIN");
        string changed = Path.Combine(restored.Destination, "MODE.BIN");
        Assert.Equal("RAR4 Unix mode\n", File.ReadAllText(changed));
#if NET6_0_OR_GREATER
        if (!OperatingSystem.IsWindows()) {
            const UnixFileMode execute = UnixFileMode.UserExecute | UnixFileMode.GroupExecute | UnixFileMode.OtherExecute;
            UnixFileMode defaultMode = File.GetUnixFileMode(original);
            UnixFileMode restoredMode = File.GetUnixFileMode(changed);
            Assert.Equal((UnixFileMode)0, defaultMode & execute);
            Assert.Equal(UnixFileMode.UserExecute | UnixFileMode.OtherExecute, restoredMode & execute);
            Assert.Equal(defaultMode & ~execute, restoredMode & ~execute);
        }
#else
        Assert.Equal(File.ReadAllBytes(original), File.ReadAllBytes(changed));
#endif
    }

    [Fact]
    public void ReadsProducerMemberWith128KiBDictionary() {
        using var inspection = ArchiveReader.Open(Fixture("compressed-624.rar"));
        Assert.Equal(ArchiveFormat.RarLegacy, inspection.Format);
        var member = Assert.Single(inspection.Entries);
        Assert.Equal("TEXT.TXT", member.RawName);
        Assert.Equal(114688, member.Length);
        Assert.Equal((ushort)0x33, member.RawCompression);
        Assert.True(member.CanRead, member.Diagnostic?.Message);
        using var output = new MemoryStream();
        inspection.CopyTo(member.Ordinal, output);
        Assert.Equal("148542409a867b58b5764e7957ae693db6cb6a461ed6e1cee191cd650427f6b9", Hash(output.ToArray()));
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify().Members).Status);
    }

    [Fact]
    public void DeferringTheLegacyRarInventoryLimitStillCapsEverySelectedRead() {
        string fixture = Fixture("stored-290.rar");
        const int length = 105600;
        var defaults = Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReader.Open(fixture, new ArchiveReaderOptions { MaxEntryBytes = length - 1 }));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes), defaults.LimitName);

        var budget = new ArchiveOperationBudget();
        using var inspection = ArchiveReader.Open(fixture, new ArchiveReaderOptions {
            MaxEntryBytes = length - 1,
            DeferRarLegacyEntrySizeLimitUntilRead = true,
            OperationBudget = budget
        });
        var entry = Assert.Single(inspection.Entries);
        Assert.Equal(length, entry.Length);
        int[] selected = { entry.Ordinal };
        using var output = new MemoryStream();
        long workBefore = budget.Usage.DecompressionWorkBytes;

        foreach (Action read in new Action[] {
            () => inspection.PlanRead(selected),
            () => inspection.OpenRead(entry.Ordinal),
            () => inspection.CopyTo(entry.Ordinal, output),
            () => inspection.Verify(selected),
            () => inspection.ReadMembers(selected, length),
            () => inspection.ReadMembers(selected, length, ArchiveMemberStorage.TemporaryFile)
        }) {
            var error = Assert.Throws<OfficeLimitExceededException>(read);
            Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes), error.LimitName);
        }

        Assert.Equal(0, output.Length);
        Assert.Equal(0, budget.Usage.SelectedBytes);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
        Assert.Equal(workBefore, budget.Usage.DecompressionWorkBytes);
    }

    [Fact]
    public void ReadsTheCompleteSplitMemberAfterCallerVolumesClose() {
        using var inspection = OpenSplit();
        var entry = Assert.Single(inspection.Entries);
        Assert.Equal(ArchiveCompression.Stored, entry.Compression);
        Assert.Equal(105600, entry.Length);
        var plan = inspection.PlanRead(new[] { entry.Ordinal });
        Assert.Equal(entry.Length, plan.DecodedBytes);
        Assert.True(plan.DecompressionWorkBytes > plan.DecodedBytes);
        using var batch = inspection.ReadMembers(new[] { entry.Ordinal }, entry.Length);
        Assert.Equal(entry.Length, batch.DecodedBytes);
        using var output = new MemoryStream();
        Assert.Single(batch.Members).Content.CopyTo(output);
        Assert.Equal(FullHash, Hash(output.ToArray()));
        Assert.Equal(entry.Length, inspection.PlanRead(new[] { entry.Ordinal }).DecompressionWorkBytes);
    }

    [Fact]
    public void ReadsAFourPartMemberWithAnEntryLimitOfOne() {
        using var first = File.OpenRead(Fixture("split", "vol.part1.rar"));
        using var second = File.OpenRead(Fixture("split", "vol.part2.rar"));
        using var third = File.OpenRead(Fixture("split", "vol.part3.rar"));
        using var fourth = File.OpenRead(Fixture("split", "vol.part4.rar"));
        Stream[] volumes = { first, second, third, fourth };
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxEntryCount = 1 });
        var options = new ArchiveMemberReadOptions { MaxEntryCount = 1, OperationBudget = budget };

        var member = Assert.Single(ArchiveFormatReader.ReadRarLegacyVolumes(volumes, options));
        Assert.Equal("FULL.BIN", member.RelativePath);
        Assert.Equal(FullHash, Hash(member.Data));
        Assert.Equal(1, budget.Usage.EntryCount);
        Assert.Equal(volumes.Sum(volume => volume.Length), budget.Usage.InputBytes);
    }

    [Theory]
    [InlineData("dos", "VOL.RAR", "VOL.R00", "e11c7e74bc49bfba7de4e4334ce77ef45349d4acdb40c57b736cacdf99d4036a")]
    [InlineData("border", "border.part1.rar", "border.part2.rar", "34c1a80727ae15dffe7561e73507e4e006e6799867fbb66e273b6deeecee2588")]
    public void ExtractsMembersAcrossTerminalZeroPartsAndFooterOnlyBoundaries(string folder, string first,
        string second, string firstHash) {
        using var output = new ArchiveFixtures();
        string[] volumes = { Fixture(folder, first), Fixture(folder, second) };
        var options = new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.RarLegacy } };
        ArchiveExtractionResult result = ArchiveExtractor.ExtractRarLegacyVolumes(volumes, output.Destination, options);
        Assert.Equal(ArchiveFormat.RarLegacy, result.Format);
        Assert.Equal(new[] { "A.BIN", "B.BIN" }, result.Files.Select(file => file.RelativePath));
        Assert.Equal(firstHash, Hash(File.ReadAllBytes(Path.Combine(output.Destination, "A.BIN"))));
        Assert.Equal(SecondHash, Hash(File.ReadAllBytes(Path.Combine(output.Destination, "B.BIN"))));
    }

    [Fact]
    public void ReadsOldVolumePathsWithAPartNumberInTheSharedStem() {
        using var output = new ArchiveFixtures();
        string first = Path.Combine(output.Root, "backup.part1.rar");
        string second = Path.Combine(output.Root, "backup.part1.r00");
        File.Copy(Fixture("dos", "VOL.RAR"), first);
        File.Copy(Fixture("dos", "VOL.R00"), second);

        var options = new ArchiveExtractionOptions { IncludeFile = name => name == "B.BIN" };
        var result = ArchiveExtractor.ExtractRarLegacyVolumes(new[] { first, second }, output.Destination, options);
        Assert.Equal("B.BIN", Assert.Single(result.Files).RelativePath);
        Assert.Equal(SecondHash, Hash(File.ReadAllBytes(Path.Combine(output.Destination, "B.BIN"))));
    }

    [Fact]
    public void ReadsAStoredMemberWithCompleteExtendedTimeFields() {
        using var source = File.OpenRead(Fixture("extended-time-624.rar"));
        var member = Assert.Single(ArchiveFormatReader.ReadRarLegacy(source));
        Assert.Equal("FULL.BIN", member.RelativePath);
        Assert.Equal(Encoding.ASCII.GetBytes("RAR4 extended time\n"), member.Data);
    }

    [Theory]
    [InlineData("truncated-time-descriptor.rar", "extended-time descriptor")]
    [InlineData("truncated-time-fraction.rar", "extended-time fields")]
    public void RejectsTruncatedExtendedTimeAfterTheHeaderChecksumPasses(string fixture, string field) {
        var failure = Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(Fixture("controls", fixture)));
        Assert.Contains(field, failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("bad-volume-number.part2.rar", "volume number")]
    [InlineData("bad-continuation-name.part2.rar", "continuation does not match")]
    public void RejectsContinuationIdentityAndDeclaredVolumeNumber(string control, string reason) {
        var failure = Assert.Throws<OfficeInvalidFileException>(() => OpenSplit(2, control));
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void RejectsAnAbsentRequiredSuccessorInBothNamingSchemes() {
        foreach (string[] names in new[] {
            new[] { "split", "vol.part1.rar" }, new[] { "dos", "VOL.RAR" }
        }) {
            using var source = File.OpenRead(Fixture(names));
            var failure = Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadRarLegacy(source));
            Assert.Contains("successor volume", failure.Message, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Theory]
    [InlineData(2, "bad-volume-crc.part2.rar", "volume checksum")]
    [InlineData(1, "bad-split-crc.part1.rar", "part checksum")]
    [InlineData(4, "bad-terminal-crc.part4.rar", "member checksum")]
    public void CopyToLeavesTheCallerUntouchedForAllSplitChecksumScopes(int ordinal, string control, string reason) {
        using var inspection = OpenSplit(ordinal, control);
        using var destination = new MemoryStream();
        destination.WriteByte(0x71);
        var failure = Assert.Throws<OfficeInvalidFileException>(() => inspection.CopyTo(0, destination));
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(new byte[] { 0x71 }, destination.ToArray());
    }

    [Fact]
    public void PassiveInventoryDefersPayloadChecksumAndExtractionDoesNotPublishCorruption() {
        string path = Fixture("controls", "bad-file-data.rar");
        using var inspection = ArchiveReader.Open(path);
        Assert.True(Assert.Single(inspection.Entries).CanRead);
        var status = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Invalid, status.Status);
        using var output = new ArchiveFixtures();
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(path, output.Destination));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void PassiveInventoryRejectsABadHeaderChecksum() {
        var failure = Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(Fixture("controls", "bad-main-crc.rar")));
        Assert.Contains("header checksum", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void VerifyReportsBothMembersWhenTheSharedFooterIsInvalid() {
        using var first = File.OpenRead(Fixture("border", "border.part1.rar"));
        using var last = File.OpenRead(Fixture("controls", "bad-border-volume-crc.part2.rar"));
        const int footerSize = 20;
        const int firstMemberSize = 32691;
        long work = first.Length + last.Length - 2 * footerSize + firstMemberSize;
        using var inspection = ArchiveReader.OpenRarLegacyVolumes(new[] { first, last },
            new ArchiveReaderOptions { MaxDecompressionWorkBytes = work });

        var result = inspection.Verify().Members;
        Assert.Equal(2, result.Count);
        Assert.All(result, member => Assert.Equal(ArchiveVerificationStatus.Invalid, member.Status));
        Assert.Equal(work, inspection.DecompressionWorkBytes);
    }

    [Fact]
    public void RejectsAnUnmarkedFooterBearingOldVolumeWithoutAnOrdinal() {
        using var source = File.OpenRead(Fixture("controls", "unmarked-old-last.r00"));
        var failure = Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(source));
        Assert.Contains("first volume", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(10, 0x02)]
    [InlineData(23, 0x08)]
    public void EmbeddedCommentFlagsReportUnsupportedBeforeOrdinaryHeaderCrc(int flagsOffset, byte flag) {
        byte[] bytes = File.ReadAllBytes(Fixture("stored-290.rar"));
        Assert.Equal(0, bytes[flagsOffset] & flag);
        bytes[flagsOffset] |= flag;
        using var source = new MemoryStream(bytes, writable: false);
        var failure = Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(source));
        Assert.Contains("comment", failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("stored-290.rar")]
    [InlineData("compressed-624.rar")]
    public void RejectsTrailingBytesWithAndWithoutAnEndRecord(string name) {
        byte[] bytes = File.ReadAllBytes(Fixture(name));
        using var source = new MemoryStream(bytes.Concat(new byte[] { 0 }).ToArray(), writable: false);
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(source));
    }

    [Fact]
    public void RejectsAReadBelowTheDeclaredMemberBudgetBeforeReturningAStream() {
        var options = new ArchiveReaderOptions { MaxExpandedBytes = 105599 };
        using var inspection = ArchiveReader.Open(Fixture("stored-290.rar"), options);
        var failure = Assert.Throws<OfficeLimitExceededException>(() => inspection.OpenRead(0));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxExpandedBytes), failure.LimitName);
        Assert.Equal(0, inspection.ReadBytes);
    }

    private static ArchiveReader OpenSplit(int changedOrdinal = 0, string? replacement = null) {
        var inputs = new List<Stream>();
        try {
            for (int ordinal = 1; ordinal <= 4; ordinal++) {
                string path = ordinal == changedOrdinal ? Fixture("controls", replacement!) : Fixture("split", $"vol.part{ordinal}.rar");
                inputs.Add(File.OpenRead(path));
            }
            return ArchiveReader.OpenRarLegacyVolumes(inputs);
        } finally {
            foreach (Stream input in inputs) input.Dispose();
        }
    }

    private static string Fixture(params string[] parts) =>
        Path.Combine(new[] { AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy" }.Concat(parts).ToArray());

    private static string Hash(byte[] bytes) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", "").ToLowerInvariant();
    }
}
