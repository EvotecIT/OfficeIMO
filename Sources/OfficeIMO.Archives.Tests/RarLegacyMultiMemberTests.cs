using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyMultiMemberTests {
    private const string NativeFirstHash = "43a632017af32bfcb4e65237b6e9c2a7ef53a787157e2c9a2d7327b0f2bd7e07";
    private const string NativeLastHash = "4907ad127c9dcce4b4d9d283446e3ae847e7d1bede76d37007cc41329f6ec61f";
    private const string AuthoredFirstHash = "40cd7b93909f4d2640370c7db09600e61b989457c480b4e711efc11d1a831e10";
    private const string AuthoredLastHash = "d30a153da5ef31478f536ec9dbe1182fd5ad1d9dd6376199aaba9cbf31eff2ff";

    [Theory]
    [InlineData("native-mixed", 99)]
    [InlineData("native-default-time-64k", 99)]
    [InlineData("native-explicit-time-64k", 99)]
    [InlineData("native-empty-store", 0)]
    public void ReadsIndependentlyCompressedAndStoredSiblingsInTheRequestedOrder(string fixture, int storedLength) {
        using var inspection = ArchiveReader.Open(Fixture(fixture));
        Assert.Equal(new[] { "A-FIRST.BIN", "B-MIDDLE.STO", "C-SECOND.BIN" }, inspection.Entries.Select(entry => entry.RawName));
        Assert.Equal(new[] { ArchiveCompression.RarLegacy, ArchiveCompression.Stored, ArchiveCompression.RarLegacy },
            inspection.Entries.Select(entry => entry.Compression));

        using var batch = inspection.ReadMembers(new[] { 2, 0, 1 }, 16412 + 1028 + storedLength, ArchiveMemberStorage.TemporaryFile);
        Assert.Equal(new[] { 2, 0, 1 }, batch.Members.Select(member => member.Entry.Ordinal));
        Assert.Equal(storedLength, batch.Members[2].Content.Length);
        Assert.Equal(NativeLastHash, Digest(batch.Members[0].Content));
        Assert.Equal(NativeFirstHash, Digest(batch.Members[1].Content));
        Assert.Equal(storedLength == 0 ? "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855"
            : "a1a8a371a74c8c4e6e1c940b3006ddf7065af4308e3796cda87bb8d4abcea764", Digest(batch.Members[2].Content));
    }

    [Fact]
    public void ExtractsTheChildBeforeItsExplicitDirectoryRecord() {
        using var output = new ArchiveFixtures();
        ArchiveExtractionResult result = ArchiveReader.Extract(Fixture("native-nested"), output.Destination);
        Assert.Equal(new[] { "A-FIRST.BIN", "B-MIDDLE.STO", "C-SECOND.BIN", "D-DOCS/PAGE.BIN" },
            result.Files.Select(member => member.RelativePath));
        using var child = File.OpenRead(Path.Combine(output.Destination, "D-DOCS", "PAGE.BIN"));
        Assert.Equal("158ce10f2c9478e2f7f0c5ce3e5e87d632b12442c498de4b58e1eb5fb34cb67f", Digest(child));
    }

    [Fact]
    public void HighCompressionLzMemberMatchesItsIndependentSiblingByteForByte() {
        using var inspection = ArchiveReader.Open(Fixture("authored-method35-neighbor"));
        Assert.Equal((ushort)0x35, inspection.Entries[1].RawCompression);
        Assert.All(inspection.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
        using var batch = inspection.ReadMembers(new[] { 1, 2 }, 2 * 1065);
        using var actual = new MemoryStream();
        using var expected = new MemoryStream();
        batch.Members[0].Content.CopyTo(actual);
        batch.Members[1].Content.CopyTo(expected);
        Assert.Equal(expected.ToArray(), actual.ToArray());
        expected.Position = 0;
        Assert.Equal(AuthoredLastHash, Digest(expected));
    }

    [Theory]
    [InlineData("authored-ppm-neighbor", ArchiveVerificationStatus.Unsupported)]
    [InlineData("control-corrupt-ppm-neighbor", ArchiveVerificationStatus.Unsupported)]
    [InlineData("control-supported-neighbor-data-crc", ArchiveVerificationStatus.Invalid)]
    public void VerifiesIndependentSiblingsBesideAnUnavailableMember(string fixture, ArchiveVerificationStatus middleStatus) {
        using var inspection = ArchiveReader.Open(Fixture(fixture));
        Assert.Equal(new[] { ArchiveVerificationStatus.Verified, middleStatus, ArchiveVerificationStatus.Verified },
            inspection.Verify().Members.Select(member => member.Status));
        if (middleStatus == ArchiveVerificationStatus.Unsupported) {
            Assert.Equal("RAR_LEGACY_COMPRESSION", inspection.Entries[1].Diagnostic?.Code);
            Assert.Contains("PPMd", inspection.Entries[1].Diagnostic!.Message, StringComparison.Ordinal);
        }
        using var batch = inspection.ReadMembers(new[] { 2, 0 }, 41 + 1065);
        Assert.Equal(AuthoredLastHash, Digest(batch.Members[0].Content));
        Assert.Equal(AuthoredFirstHash, Digest(batch.Members[1].Content));
    }

    [Theory]
    [InlineData("authored-terminal-01-following-retained", ArchiveVerificationStatus.Unsupported)]
    [InlineData("control-carryover-recent", ArchiveVerificationStatus.Invalid)]
    [InlineData("control-carryover-last", ArchiveVerificationStatus.Invalid)]
    [InlineData("control-carryover-window", ArchiveVerificationStatus.Invalid)]
    public void DoesNotInheritAnyStateFromThePreviousMember(string fixture, ArchiveVerificationStatus nextStatus) {
        using var inspection = ArchiveReader.Open(Fixture(fixture));
        Assert.Equal(new[] { ArchiveVerificationStatus.Verified, nextStatus }, inspection.Verify().Members.Select(member => member.Status));
    }

    [Fact]
    public void ReadsFreshMembersOnEitherSideOfStoreDespiteTheFirstTerminalHint() {
        using var source = File.OpenRead(Fixture("authored-terminal-00-store-between"));
        var members = ArchiveFormatReader.ReadRarLegacy(source);
        Assert.Equal(3, members.Count);
        Assert.Equal("A-FIRST.BIN", members[0].RelativePath);
        Assert.Equal("C-SECOND.BIN", members[2].RelativePath);
        using var first = new MemoryStream(members[0].Data, writable: false);
        using var last = new MemoryStream(members[2].Data, writable: false);
        Assert.Equal(AuthoredFirstHash, Digest(first));
        Assert.Equal(AuthoredLastHash, Digest(last));
    }

    [Theory]
    [InlineData("control-neighbor-header-crc", "header checksum")]
    [InlineData("control-neighbor-exttime-short", "extended-time fields")]
    [InlineData("control-neighbor-packed-extent", "packed member extends")]
    [InlineData("control-neighbor-split-flag", "outside a volume set")]
    public void RefusesToGuessAnotherHeaderAfterOuterDamage(string fixture, string message) {
        var error = Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(Fixture(fixture)));
        Assert.Contains(message, error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ADeclaredDependencyOnAnyMemberKeepsTheIndependentCodecOut() {
        using var inspection = ArchiveReader.Open(Fixture("control-neighbor-solid-flag"));
        Assert.Equal(3, inspection.Entries.Count);
        Assert.All(inspection.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Unsupported, member.Status));
    }

    [Fact]
    public void ChargesRetainedTablesAgainstTheArchiveMetadataLimit() {
        var options = new ArchiveReaderOptions { MaxMetadataBytes = 4500 };
        string standalone = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "general-v29", "native-short-256.rar");
        using var single = ArchiveReader.Open(standalone, options);
        Assert.True(Assert.Single(single.Entries).CanRead);

        var limit = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(Fixture("native-mixed"), options));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxMetadataBytes), limit.LimitName);
    }

    [Fact]
    public void OpensMoreMembersThanTheTablesItKeeps() {
        byte[] single = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "general-v29", "native-short-256.rar"));
        byte[] record = single.Skip(20).Take(single.Length - 27).ToArray();
        using var many = new MemoryStream();
        many.Write(single, 0, 20);
        for (int i = 0; i < 20000; i++) many.Write(record, 0, record.Length);
        many.Write(single, single.Length - 7, 7);
        many.Position = 0;

        using var archive = ArchiveReader.Open(many);
        Assert.Equal(20000, archive.Entries.Count);
        using var first = new MemoryStream();
        using var last = new MemoryStream();
        archive.CopyTo(0, first);
        archive.CopyTo(19999, last);
        Assert.Equal(first.ToArray(), last.ToArray());
    }

    [Fact]
    public void DiscoveryStagesVerifiedSiblingsOnceAroundADeferredUnsupportedMember() {
        const int boundaryBeforeLast = 869;
        byte[] mixed = File.ReadAllBytes(Fixture("native-mixed"));
        byte[] filtered = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "filters", "refuse-unknown-program.rar"));
        // The fixed-size source main and footer are excluded. The known file record and its checked packed extent are unchanged.
        byte[] combined = mixed.Take(boundaryBeforeLast).Concat(filtered.Skip(20).Take(filtered.Length - 27)).Concat(mixed.Skip(boundaryBeforeLast)).ToArray();
        int[] ordinals = { 3, 2, 0 };
        using var strict = ArchiveReader.Open(new MemoryStream(combined, writable: false));
        Assert.True(strict.Entries[2].CanRead);
        Assert.Throws<RarLegacy.Rar29Decoder.UnsupportedProfileException>(() => strict.ReadMembers(ordinals, long.MaxValue, ArchiveMemberStorage.TemporaryFile));

        long planned = strict.PlanRead(ordinals).SelectedBytes;
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = planned });
        using var inspection = ArchiveReader.Open(new MemoryStream(combined, writable: false),
            new ArchiveReaderOptions { OperationBudget = budget });
        using var batch = inspection.ReadDiscoveredLegacyRarMembersToTemporaryStorage(ordinals, planned, default);
        Assert.Equal(new[] { 3, 0 }, batch.Members.Select(member => member.Entry.Ordinal));
        Assert.Equal(16412 + 1028, batch.SelectedBytes);
        Assert.Equal(planned, budget.Usage.SelectedBytes);
        Assert.Equal(NativeLastHash, Digest(batch.Members[0].Content));
        Assert.Equal(NativeFirstHash, Digest(batch.Members[1].Content));
    }

    [Fact]
    public void DiscoveryPropagatesCorruptionAndExtractionRemainsAtomic() {
        string path = Fixture("control-supported-neighbor-data-crc");
        using var inspection = ArchiveReader.Open(path);
        Assert.Throws<OfficeInvalidFileException>(() => inspection.ReadDiscoveredLegacyRarMembersToTemporaryStorage(new[] { 0, 1, 2 }, long.MaxValue, default));

        using var output = new ArchiveFixtures();
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(path, output.Destination));
        Assert.False(Directory.Exists(output.Destination));
    }

    private static string Digest(Stream source) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(source)).Replace("-", "").ToLowerInvariant();
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "multi-nonsolid-v29", name + ".rar");
}
