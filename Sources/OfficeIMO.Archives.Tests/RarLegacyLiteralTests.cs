using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyLiteralTests {
    private const string LiteralReference = "independent-two-literal.rar";

    [Theory]
    [InlineData("alphabet-8.rar", 65, "bb6717164a9c569e7b3bf29fcabb9384e7675a8fa588117aef009c8f61d524e0")]
    [InlineData("alphabet-16.rar", 257, "f080e2ffdc0b75f8a104c9044ef9a1371ba3ccf2889fb084b87b4e7bdb115584")]
    [InlineData("alphabet-24.rar", 577, "e148df693de468d6df7956fe965038b5ba00275dd257bb53b01d46a7d4a82f68")]
    [InlineData("alphabet-32.rar", 1025, "8a940c957e7dc395b52a201a8c2ba0af19b37afd36942645092ef1b78f9ec3e0")]
    [InlineData("alphabet-64.rar", 4097, "428a5fe3ac1a3211c621f9ce88d6eb57ddf73613215a7cf828140d0fba25afb5")]
    [InlineData("equivalent-long-repeat.rar", 257, "f080e2ffdc0b75f8a104c9044ef9a1371ba3ccf2889fb084b87b4e7bdb115584")]
    [InlineData("authored-full-byte-alphabet.rar", 516, "a9bb3bde7f02cb3e6f5997d1ef89700076712adb6411d4eef7896d380cae98c1")]
    [InlineData(LiteralReference, 410, "e0abd5a4dfcd61ac44a724cb695be66b82fe5c9f686ea17dd83f55b2d3ccbd83")]
    [InlineData("literal-alternate-terminal.rar", 410, "e0abd5a4dfcd61ac44a724cb695be66b82fe5c9f686ea17dd83f55b2d3ccbd83")]
    public void ReadsIndependentlyVerifiedLiteralMembers(string fixture, int length, string digest) {
        using var inspection = ArchiveInspector.Open(Fixture(fixture));
        ArchiveEntry member = Assert.Single(inspection.Entries);
        Assert.Equal(ArchiveCompression.RarLegacy, member.Compression);
        Assert.Equal((ushort)0x33, member.RawCompression);
        Assert.Equal("PAYLOAD.BIN", member.RawName);
        Assert.Equal(length, member.Length);
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify().Members).Status);

        using var archive = File.OpenRead(Fixture(fixture));
        var sourceMember = Assert.Single(ArchiveFormatReader.ReadRarLegacy(archive));
        Assert.Equal(length, sourceMember.Data.Length);
        using var sha = SHA256.Create();
        Assert.Equal(digest, BitConverter.ToString(sha.ComputeHash(sourceMember.Data)).Replace("-", "").ToLowerInvariant());
    }

    [Theory]
    [InlineData("forced-ppm.rar")]
    [InlineData("incomplete-literal-table-control.rar")]
    [InlineData("literal-without-footer.rar")]
    public void LeavesOtherValidProfilesUnsupported(string fixture) {
        using var inspection = ArchiveInspector.Open(Fixture(fixture));
        var member = Assert.Single(inspection.Entries);
        var result = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Unsupported, result.Status);
        Assert.Equal("RAR_LEGACY_COMPRESSION", result.Code);
        Assert.ThrowsAny<NotSupportedException>(() => inspection.OpenRead(member.Ordinal));
    }

    [Theory]
    [InlineData("literal-truncated-precode.rar", "RAR_LEGACY_LITERAL_TABLE", "truncated")]
    [InlineData("literal-bad-crc.rar", "ARCHIVE_INTEGRITY", "checksum")]
    [InlineData("literal-extra-packed-byte.rar", "ARCHIVE_INTEGRITY", "extra packed bytes")]
    public void ReportsCorruptionWithoutPublishingCallerOutput(string fixture, string diagnostic, string reason) {
        string path = Fixture(fixture);
        using var inspection = ArchiveInspector.Open(path);
        Assert.Single(inspection.Entries);
        var result = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Invalid, result.Status);
        Assert.Equal(diagnostic, result.Code);

        using var destination = new MemoryStream();
        destination.WriteByte(0x71);
        var error = Assert.Throws<ArchiveCorruptionException>(() => inspection.CopyTo(0, destination));
        Assert.Contains(reason, error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(new byte[] { 0x71 }, destination.ToArray());

        using var output = new ArchiveFixtures();
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(path, output.Destination));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void ChargesTableProbeAndReportsTheSubsequentVerifiedReadCost() {
        var budget = new ArchiveOperationBudget();
        using var inspection = ArchiveInspector.Open(Fixture(LiteralReference), new ArchiveInspectionOptions { OperationBudget = budget });
        long probeWork = budget.Usage.DecompressionWorkBytes;
        Assert.True(probeWork > 0);
        Assert.Equal(0, budget.Usage.SelectedBytes);
        Assert.Equal(0, budget.Usage.ExpandedBytes);
        var plan = inspection.PlanRead(new[] { 0 });
        Assert.Equal(410, plan.SelectedBytes);
        Assert.True(plan.DecompressionWorkBytes > plan.SelectedBytes);
        Assert.Equal(probeWork, budget.Usage.DecompressionWorkBytes);

        var options = new ArchiveInspectionOptions { MaxDecompressionWorkBytes = probeWork + plan.DecompressionWorkBytes - 1 };
        using var limited = ArchiveInspector.Open(Fixture(LiteralReference), options);
        using var destination = new MemoryStream();
        var failure = Assert.Throws<OfficeInspectionResourceLimitException>(() => limited.CopyTo(0, destination));
        Assert.Equal(nameof(ArchiveInspectionOptions.MaxDecompressionWorkBytes), failure.LimitName);
        Assert.Equal(0, destination.Length);

        using var batch = inspection.ReadMembersToTemporaryStorage(new[] { 0 }, plan.SelectedBytes);
        Assert.Equal(410, Assert.Single(batch.Members).Content.Length);
        Assert.Equal(probeWork + plan.DecompressionWorkBytes, budget.Usage.DecompressionWorkBytes);
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "literal-v29", name);
}
