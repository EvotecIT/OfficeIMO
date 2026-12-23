using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class RarLegacyGeneralLzTests {
    [Theory]
    [InlineData("native-short-256", 1028, "43a632017af32bfcb4e65237b6e9c2a7ef53a787157e2c9a2d7327b0f2bd7e07")]
    [InlineData("native-new-and-recent", 1298, "158ce10f2c9478e2f7f0c5ce3e5e87d632b12442c498de4b58e1eb5fb34cb67f")]
    [InlineData("native-retained-table-distance-8192", 16412, "4907ad127c9dcce4b4d9d283446e3ae847e7d1bede76d37007cc41329f6ec61f")]
    [InlineData("authored-low-repeat", 1222, "e31e8b544dd82ee6c7ac40d69ae6805baac989005e05aeef70434c76d9de6186")]
    [InlineData("authored-table-resets-low", 1046, "f34dbb4dc13aa05f228322dd84b986dd7611c65f679d86aca620baf9677bd7da")]
    [InlineData("authored-window-65536", 65548, "d1566fae7f998a90af35d11243f51059764d2576328786211a15cc03327d9e7c")]
    [InlineData("authored-all-secondary-empty", 17, "39d7088f20a386ef23f639ace8a87d40fad88c33875de33ef11b1d380f49c626")]
    [InlineData("authored-empty-low-and-recent", 16, "181b3b1b391207a54578f1c783876949242119ea637fbd015dcabc9f9e1c9d88")]
    [InlineData("authored-retained-duplicate-terminal-00", 24, "d8d4d7978aad964de69f9c65b7505e09bbf9758c0b05ea99f2187f2e1cc2a8cc")]
    [InlineData("authored-retained-duplicate-terminal-01", 24, "d8d4d7978aad964de69f9c65b7505e09bbf9758c0b05ea99f2187f2e1cc2a8cc")]
    [InlineData("authored-delta-repeat-16", 1039, "b50ebb549377980a4e1ec2434194aeb675a084911e83ae69123ff64663fc6df0")]
    [InlineData("authored-delta-repeat-17", 1039, "b50ebb549377980a4e1ec2434194aeb675a084911e83ae69123ff64663fc6df0")]
    [InlineData("authored-delta-zero-18", 1034, "b35d8a712cd5bd8770b20781f563dff6b44f757f2e7204f6ce126b25e862f397")]
    [InlineData("authored-delta-zero-19", 1034, "b35d8a712cd5bd8770b20781f563dff6b44f757f2e7204f6ce126b25e862f397")]
    public void ReadsIndependentlyVerifiedGeneralLzMembers(string fixture, int length, string digest) {
        using var inspection = ArchiveReader.Open(Fixture(fixture));
        Assert.Equal(ArchiveFormat.RarLegacy, inspection.Format);
        var entry = Assert.Single(inspection.Entries);
        Assert.True(entry.CanRead, entry.Diagnostic?.Message);
        Assert.Equal(ArchiveCompression.RarLegacy, entry.Compression);
        Assert.Equal((ushort)0x33, entry.RawCompression);
        Assert.Equal("PAYLOAD.BIN", entry.RawName);
        Assert.Equal(length, entry.Length);

        using var batch = inspection.ReadMembers(new[] { entry.Ordinal }, length, ArchiveMemberStorage.TemporaryFile);
        using var output = Assert.Single(batch.Members).Content;
        Assert.Equal(length, output.Length);
        Assert.Equal(digest, Digest(output));
    }

    [Fact]
    public void VerifiesAndExtractsTheSameNativeGeneralLzMember() {
        string path = Fixture("native-new-and-recent");
        using var inspection = ArchiveReader.Open(path);
        var verified = Assert.Single(inspection.Verify().Members);
        Assert.Equal(ArchiveVerificationStatus.Verified, verified.Status);
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum, verified.IntegrityChecks);

        using var output = new ArchiveFixtures();
        var extracted = ArchiveReader.Extract(path, output.Destination);
        Assert.Equal("PAYLOAD.BIN", Assert.Single(extracted.Files).RelativePath);
        using var member = File.OpenRead(Path.Combine(output.Destination, "PAYLOAD.BIN"));
        Assert.Equal("158ce10f2c9478e2f7f0c5ce3e5e87d632b12442c498de4b58e1eb5fb34cb67f", Digest(member));
    }

    [Fact]
    public void ReadsOrdinaryNativeLzThroughTheLegacyReader() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "literal-v29", "general-matches.rar");
        using var source = File.OpenRead(path);
        var member = Assert.Single(ArchiveFormatReader.ReadRarLegacy(source));
        Assert.Equal("PAYLOAD.BIN", member.RelativePath);
        Assert.Equal(23397, member.Data.Length);
        using var output = new MemoryStream(member.Data, writable: false);
        Assert.Equal("1143a900ea23e62cad23610c35ef928077eb05bd74e2dc1fd85cd3fd65df14a5", Digest(output));
    }

    [Theory]
    [InlineData("control-wrong-crc", ArchiveVerificationStatus.Invalid, "checksum")]
    [InlineData("control-packed-extra-byte", ArchiveVerificationStatus.Invalid, "extra packed bytes")]
    [InlineData("control-packed-trimmed", ArchiveVerificationStatus.Invalid, "truncated")]
    [InlineData("control-missing-recent", ArchiveVerificationStatus.Invalid, "recent distance")]
    [InlineData("control-vm-marker", ArchiveVerificationStatus.Invalid, "truncated")]
    [InlineData("../filters/refuse-unknown-program", ArchiveVerificationStatus.Unsupported, "filter")]
    public void KeepsFailedGeneralLzPayloadsPrivate(string fixture, ArchiveVerificationStatus status, string reason) {
        string path = Fixture(fixture);
        using var inspection = ArchiveReader.Open(path);
        var result = Assert.Single(inspection.Verify().Members);
        Assert.Equal(status, result.Status);
        Assert.Contains(reason, result.Message ?? string.Empty, StringComparison.OrdinalIgnoreCase);

        using var destination = new MemoryStream();
        destination.WriteByte(0x71);
        if (status == ArchiveVerificationStatus.Invalid)
            Assert.Throws<OfficeInvalidFileException>(() => inspection.CopyTo(0, destination));
        else
            Assert.ThrowsAny<NotSupportedException>(() => inspection.CopyTo(0, destination));
        Assert.Equal(new byte[] { 0x71 }, destination.ToArray());
    }

    [Fact]
    public void LimitsHistoryWithoutChargingTheLiteralOnlyProfileAWindow() {
        string literal = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "literal-v29", "independent-two-literal.rar");
        using var withoutHistory = ArchiveReader.Open(literal,
            new ArchiveReaderOptions { MaxWindowBytes = 1 });
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(withoutHistory.Verify().Members).Status);

        using var limited = ArchiveReader.Open(Fixture("authored-window-65536"),
            new ArchiveReaderOptions { MaxWindowBytes = 65535 });
        using var output = new MemoryStream();
        var limit = Assert.Throws<OfficeLimitExceededException>(() => limited.CopyTo(0, output));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), limit.LimitName);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void ReadsWithARollingHistoryEqualToTheLargestMatchDistance() {
        string path = Fixture("native-short-256");
        using var inspection = ArchiveReader.Open(path, new ArchiveReaderOptions { MaxWindowBytes = 256 });
        using var output = inspection.OpenRead(0);
        Assert.Equal("43a632017af32bfcb4e65237b6e9c2a7ef53a787157e2c9a2d7327b0f2bd7e07", Digest(output));

        using var limited = ArchiveReader.Open(path, new ArchiveReaderOptions { MaxWindowBytes = 255 });
        var limit = Assert.Throws<OfficeLimitExceededException>(() => limited.OpenRead(0));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxWindowBytes), limit.LimitName);
    }

    [Fact]
    public void ChargesLaterTablesAgainstTheSameWorkLimit() {
        string path = Fixture("native-retained-table-distance-8192");
        var budget = new ArchiveOperationBudget();
        using var inspection = ArchiveReader.Open(path, new ArchiveReaderOptions { OperationBudget = budget });
        long minimum = budget.Usage.DecompressionWorkBytes + inspection.PlanRead(new[] { 0 }).DecompressionWorkBytes;
        Assert.Equal(ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify().Members).Status);
        Assert.True(budget.Usage.DecompressionWorkBytes > minimum);

        using var limited = ArchiveReader.Open(path, new ArchiveReaderOptions { MaxDecompressionWorkBytes = minimum });
        using var output = new MemoryStream();
        var limit = Assert.Throws<OfficeLimitExceededException>(() => limited.CopyTo(0, output));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes), limit.LimitName);
        Assert.Equal(0, output.Length);
    }

    private static string Digest(Stream source) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(source)).Replace("-", "").ToLowerInvariant();
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRarLegacy", "general-v29", name + ".rar");
}
