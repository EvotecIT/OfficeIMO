using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed partial class Rar5ArchiveTests {
    private const string FilteredProducerHash = "fa2691bb1a34832bb4414aa4f81c90637d6fd872f2667305c55eeb21bbc90223";

    [Theory]
    [InlineData("padding-ones", 5, "1e2c4e39930aac90da76e806d49cb1e70b834f1392be88bb716c3fcb073d48a4")]
    [InlineData("repeat-length-after-zero-run", 8, "5ad984455aa15142de4012959694e784016c71245e64e0c675ecf132acea9390")]
    [InlineData("overlap-cross-block", 23, "aae480dfef95437745929ea81ebf4a49c160f41e8211d665446c4e05da2b2719")]
    [InlineData("all-length-slot-edges", 98857, "b72dfd4c0edc632f4edccfb8c2175ca2e3ea683d43a0366e58da3cb1346f2bea")]
    [InlineData("offset-huffman-low", 266376, "7e3ff6dc963a78c6afe97198a52f9b52168f958f6b0c5973413715cb775db1c0")]
    [InlineData("dictionary-window-crossing", 139321, "7e238dee1930e595485ad4883425b238b9129d5a6306faeb65652486df98aee9")]
    [InlineData("delta-channels-and-raw-history", 22, "d44682329bd76d32f4c0b21135cc3d2305b441f0f21318c70e3cb82a72b1dd8b")]
    [InlineData("delta-pending-across-block", 518, "e50b84c1248e0e4907929d32b7330880ae9d51bd375698964b5151da0314c184")]
    [InlineData("x86-type-1", 41, "cc30386784ef911ff91faa13fe79d9d102e0d9e406f17ebfcb8890c613cf43fd")]
    [InlineData("x86-type-2", 41, "f8356a48c8f14837885e9d62a30691935f03512760b6b8a8fec3f2d96268b6a7")]
    [InlineData("arm-absolute-word-offset", 21, "04fd2dea865e18b0d54bdee0318fb32c119fc5571bab7e9dd43baf4f0d656bc4")]
    [InlineData("new-tables-preserve-history", 6, "c1139b4230ae439a9c75a8040a10a5e95b03b6ff4793bf667c2e4f2af6703c0e")]
    [InlineData("producer-m3", 1736704, "60e52025419defcf1fba09a96aebf0bd652abd7330bf9af3e166f5278e7daf6d")]
    [InlineData("observe-empty-compressed-member", 0, "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855")]
    [InlineData("filter-order-forward", 19, "ead83520215da869ce7ddd7e86bb4a1888fb301bf26ff89d21fee4099a093cb5")]
    public void ReadsCompressedWireVectorsWithIndependentlyVerifiedPlaintext(string fixture, long size, string hash) {
        ArchiveMemberData decoded = Assert.Single(ArchiveFormatReader.ReadRar5(Fixture(fixture + ".rar")));
        Assert.Equal(size, decoded.Length);
        using var plaintext = new MemoryStream(decoded.Data, writable: false);
        Assert.Equal(hash, Sha256(plaintext));
    }

    [Theory]
    [InlineData("observe-header-xor", "block header check")]
    [InlineData("observe-reserved-bit-five", "reserved header flags")]
    [InlineData("observe-missing-last-marker", "complete final block")]
    [InlineData("observe-no-first-table", "no Huffman tables")]
    [InlineData("observe-trailing-byte", "trailing bytes")]
    [InlineData("observe-crc-mismatch", "CRC-32")]
    [InlineData("observe-partially-announced-code", "announced bits")]
    [InlineData("observe-distance-before-available-history", "available history")]
    [InlineData("observe-unfinished-filter", "filter region")]
    [InlineData("observe-uninitialized-repeat", "uninitialized match")]
    [InlineData("filter-order-reverse", "out of order")]
    public void RejectsMalformedCompressedMembersBeforeWritingToTheCaller(string fixture, string reason) {
        using var input = new MemoryStream(Fixture(fixture + ".rar"), writable: false);
        using var archive = ArchiveReader.Open(input);
        Assert.True(Assert.Single(archive.Entries).CanRead);
        using var output = new MemoryStream();
        output.WriteByte(42);
        long previousPosition = output.Position;
        var error = Assert.Throws<OfficeInvalidFileException>(() => archive.CopyTo(0, output));
        Assert.Contains(reason, error.Message, StringComparison.Ordinal);
        Assert.Equal(previousPosition, output.Position);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Theory]
    [InlineData("observe-unpacked-too-small.rar", "expands past its declared size")]
    [InlineData("observe-unpacked-too-large.rar", "length differs from its declared size")]
    public void EnforcesBothDeclaredUnpackedSizeBoundsWithoutAPayloadChecksum(string fixture, string reason) {
        using var input = new MemoryStream(Fixture(fixture), writable: false);
        using var archive = ArchiveReader.Open(input);
        Assert.True(Assert.Single(archive.Entries).CanRead);
        using var output = new MemoryStream();
        var error = Assert.Throws<OfficeInvalidFileException>(() => archive.CopyTo(0, output));
        Assert.Contains(reason, error.Message, StringComparison.Ordinal);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void LargerRar5DictionariesRequireExplicitAdmissionAndWindowSpace() {
        byte[] data = Fixture("method-1.rar");
        data[32] = 0x51; // Keep the compressed payload and declare a 128 MiB dictionary.
        RefreshCrc(data, 16, 46);
        using var input = new MemoryStream(data, writable: false);
        var options = new ArchiveReaderOptions();
        options.UseTrustedInputLimits();
        Assert.Equal(64L << 20, options.MaxRar5DictionaryBytes);
        using (var blocked = ArchiveReader.Open(input, options)) {
            Assert.Equal(ArchiveVerificationStatus.Unsupported, Assert.Single(blocked.Verify().Members).Status);
            Assert.Contains(nameof(options.MaxRar5DictionaryBytes), Assert.Single(blocked.Entries).Diagnostic!.Message, StringComparison.Ordinal);
        }
        options = new ArchiveReaderOptions { MaxRar5DictionaryBytes = 128L << 20 };
        using var output = new MemoryStream();
        using (var limited = ArchiveReader.Open(input, options))
            Assert.Equal(nameof(options.MaxWindowBytes), Assert.Throws<OfficeLimitExceededException>(() => limited.CopyTo(0, output)).LimitName);
        Assert.Equal(0, output.Length);
        options.MaxWindowBytes = options.MaxRar5DictionaryBytes;
        using (var allowed = ArchiveReader.Open(input, options))
            allowed.CopyTo(0, output);
        output.Position = 0;
        Assert.Equal("37e32e83c18819175942bb2bdbdd43a16ea9111d4df498307d50489bec4a4f9a", Sha256(output));

        options.MaxRar5DictionaryBytes = 0;
        Assert.Throws<ArgumentOutOfRangeException>(nameof(options.MaxRar5DictionaryBytes), () => ArchiveReader.Open(input, options));
    }

    [Theory]
    [InlineData(31, 0x81, "algorithm version")]
    [InlineData(32, 0x06, "methods 1 through 5")]
    [InlineData(32, 0x51, "64 MiB")]
    public void KeepsUnsupportedCompressedProfilesVisibleInInventory(int field, byte value, string reason) {
        byte[] data = Fixture("method-1.rar");
        data[field] = value;
        RefreshCrc(data, 16, 46);
        using var input = new MemoryStream(data, writable: false);
        Rar5ArchiveEntry entry = Assert.Single(ArchiveFormatReader.ListRar5(input));
        Assert.False(entry.CanRead);

        var error = Assert.Throws<Rar5CompressionNotSupportedException>(() => ArchiveFormatReader.ReadRar5(data));
        Assert.Equal(entry.Name, error.EntryName);
        Assert.Equal(entry.CompressionMethod, error.Method);
        Assert.Equal(entry.DictionarySize, error.DictionarySize);
        Assert.Contains(reason, error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ReportsUnsupportedEncryptedDictionariesBeforeRequiringCredentials() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentRar5Encryption", "data-crc-compressed.rar");
        byte[] source = File.ReadAllBytes(path);
        Assert.Equal(0x03, source[39]);
        source[39] = 0x53; // Preserve method 3 and declare a 128 MiB dictionary.
        RefreshCrc(source, 16, 105);
        using var input = new MemoryStream(source, writable: false);
        using var inspection = ArchiveReader.Open(input);
        ArchiveEntry member = Assert.Single(inspection.Entries);

        Assert.Equal("RAR5_MEMBER", member.Diagnostic?.Code);
        Assert.Equal(ArchiveVerificationStatus.Unsupported, Assert.Single(inspection.Verify().Members).Status);
        Assert.Throws<NotSupportedException>(() => inspection.PlanRead(new[] { member.Ordinal }));
    }

    [Fact]
    public void ReadsAnUnsplitCompressedMemberInACompleteVolume() {
        byte[] data = Fixture("method-1.rar");
        data[15] = 0x01;
        RefreshCrc(data, 8, 16);
        using var input = new MemoryStream(data, writable: false);
        Stream[] volumes = { input };
        Assert.True(Assert.Single(ArchiveFormatReader.InspectRar5Volumes(volumes).Entries).CanRead);
        input.Position = 0;
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadRar5Volumes(volumes));
        Assert.Equal("DABCBAD", Encoding.ASCII.GetString(member.Data));
    }

    private static string Sha256(Stream input) {
        using var hash = SHA256.Create();
        return BitConverter.ToString(hash.ComputeHash(input)).Replace("-", string.Empty).ToLowerInvariant();
    }
}
