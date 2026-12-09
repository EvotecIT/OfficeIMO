using System.Security.Cryptography;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipArchiveTests {
    [Theory]
    [InlineData("solid-lzma2.7z", ArchiveCompression.Lzma2, true)]
    [InlineData("independent-lzma.7z", ArchiveCompression.Lzma, false)]
    public void ReadsProducerArchivesWithTheirRealFolderAndMemberBoundaries(string fixture, ArchiveCompression compression, bool solid) {
        byte[] source = ReadFixture(fixture);
        using var stream = new MemoryStream(source, writable: false);
        var entries = ArchiveFormatReader.ListSevenZip(stream);
        Assert.Equal(ArchiveEntryKind.Directory, Assert.Single(entries, entry => entry.RelativePath == "notes/empty-dir").Kind);
        SevenZipArchiveEntry empty = Assert.Single(entries, entry => entry.RelativePath == "notes/empty.txt");
        Assert.Equal(ArchiveEntryKind.File, empty.Kind);
        Assert.Equal(0, empty.Length);
        Assert.Null(empty.FolderOrdinal);

        SevenZipArchiveEntry first = Assert.Single(entries, entry => entry.RelativePath == "notes/café.txt");
        SevenZipArchiveEntry second = Assert.Single(entries, entry => entry.RelativePath == "notes/second.txt");
        Assert.Equal(compression, first.Compression);
        Assert.Equal(compression, second.Compression);
        Assert.Equal(solid, first.FolderOrdinal == second.FolderOrdinal);

        var budget = new ArchiveOperationBudget();
        var selected = ArchiveFormatReader.ReadSevenZip(source, new ArchiveMemberReadOptions {
            OperationBudget = budget,
            MaxExpandedBytes = solid ? 64L * 1024 * 1024 : first.Length,
            IncludeFile = path => path == "notes/café.txt"
        });
        ArchiveMemberData file = Assert.Single(selected);
        Assert.Equal("notes/café.txt", file.RelativePath);
        Assert.Equal(string.Concat(Enumerable.Repeat("Harbour lights, chapter two.\n", 800)), Encoding.UTF8.GetString(file.Data));
        Assert.Equal(file.Length, budget.Usage.SelectedBytes);
        if (solid) {
            Assert.True(budget.Usage.ExpandedBytes > 2 * 1024 * 1024);
            ArchiveMemberData multiChunk = Assert.Single(ArchiveFormatReader.ReadSevenZip(source, new ArchiveMemberReadOptions {
                IncludeFile = path => path == "multi.txt"
            }));
            Assert.Equal("6851f897b10d1d714125ce8f22402779a1655c476cd41813e34fbaab7a9eed2d", ContentHash(multiChunk.Data));
        }
    }

    [Fact]
    public void ContinuesAnLzma2StreamAcrossAStoredChunkWithoutResettingItsModels() {
        ArchiveMemberData member = Assert.Single(ArchiveFormatReader.ReadSevenZip(ReadFixture("mixed-lzma2.7z")));

        Assert.Equal("mixed.bin", member.RelativePath);
        Assert.Equal("091835e37b6448d55fac13bdc704637ef616b52f80cb620af73b0ad2e6d0fd16", ContentHash(member.Data));
    }

    [Fact]
    public void ListsAndReadsAnArchiveWithOnlyAnEmptyFile() {
        byte[] bytes = ReadFixture("copy.7z");
        using var stream = new MemoryStream(bytes, writable: false);
        SevenZipArchiveEntry member = Assert.Single(ArchiveFormatReader.ListSevenZip(stream));
        Assert.Equal(ArchiveEntryKind.File, member.Kind);
        Assert.Equal("notes/empty.txt", member.RelativePath);
        Assert.Empty(Assert.Single(ArchiveFormatReader.ReadSevenZip(bytes)).Data);
    }

    [Fact]
    public void ExtractsStoredDataAndRefusesToPublishAFileWithAnInvalidChecksum() {
        byte[] bytes = ReadFixture("stored.7z");
        using var good = new ArchiveFixtures();
        ArchiveExtractionResult result = ArchiveExtractor.Extract(good.Package(bytes), good.Destination,
            new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.SevenZip } });
        Assert.Equal(ArchiveFormat.SevenZip, result.Format);
        string relative = Assert.Single(result.Files).RelativePath;
        Assert.Equal("notes/café.txt", relative);
        Assert.Equal(string.Concat(Enumerable.Repeat("Harbour lights, chapter two.\n", 800)),
            File.ReadAllText(Path.Combine(good.Destination, relative)));

        bytes[32] ^= 1;
        using var bad = new ArchiveFixtures();
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveExtractor.Extract(bad.Package(bytes), bad.Destination));
        Assert.Contains("checksum", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(Directory.Exists(bad.Destination));
        Assert.Empty(Directory.GetDirectories(bad.Root, ".officeimo-archive-*"));
    }

    [Theory]
    [InlineData("streaming-solid.7z", 36)]
    [InlineData("streaming-solid-lzma.7z", 42)]
    [InlineData("streaming-solid-delta.7z", 46)]
    public void StagesOnlyTheSelectedMemberAndStillChecksTheLastSolidMember(string name, int secondDigestOffset) {
        const long folderLength = 5243393;
        byte[] archive = ReadFixture(name);
        using var good = new ArchiveFixtures();
        var options = new ArchiveExtractionOptions {
            IncludeFile = path => path == "a-small.bin",
            MaxExpandedBytes = folderLength
        };

        ArchiveExtractionResult result = ArchiveExtractor.Extract(good.Package(archive), good.Destination, options);

        ExtractedArchiveFile file = Assert.Single(result.Files);
        Assert.Equal("a-small.bin", file.RelativePath);
        Assert.Equal(513, file.Length);
        Assert.Equal(513, result.ResourceUsage.SelectedBytes);
        Assert.Equal(folderLength, result.ResourceUsage.ExpandedBytes);
        Assert.Single(Directory.GetFiles(good.Destination));
        Assert.Equal("ab182cb13c8d36bff940ecd402025009b617ea9a1d8917d6f1e6615d7ba4da3b",
            ContentHash(File.ReadAllBytes(Path.Combine(good.Destination, file.RelativePath))));

        RewriteNextHeader(archive, (data, start) => {
            // The independent producer's CRC of z-large.bin follows a-small.bin's substream digest.
            Assert.Equal(0xd6307556u, BitConverter.ToUInt32(data, start + secondDigestOffset));
            data[start + secondDigestOffset] ^= 1;
        });
        using var bad = new ArchiveFixtures();

        var error = Assert.Throws<ArchiveCorruptionException>(() =>
            ArchiveExtractor.Extract(bad.Package(archive), bad.Destination, options));

        Assert.Contains("member checksum", error.Message, StringComparison.OrdinalIgnoreCase);
        Assert.False(Directory.Exists(bad.Destination));
        Assert.Empty(Directory.GetDirectories(bad.Root, ".officeimo-archive-*"));
    }

    [Fact]
    public void RestoresTheDeltaHistoryAcrossSolidMembersWhenReadingByName() {
        byte[] archive = ReadFixture("streaming-solid-delta.7z");
        ArchiveMemberData selected = Assert.Single(ArchiveFormatReader.ReadSevenZip(archive,
            new ArchiveMemberReadOptions { IncludeFile = path => path == "z-large.bin" }));

        Assert.Equal("z-large.bin", selected.RelativePath);
        Assert.Equal("8bcb1a85c101c35881cf154094467563114839194df0b3137fc63d469974ebaa",
            ContentHash(selected.Data));
    }

    [Fact]
    public void RejectsADeltaCoderBoundToItsOwnOutput() {
        byte[] archive = ReadFixture("streaming-solid-delta.7z");
        RewriteNextHeader(archive, (data, start) => {
            Assert.Equal(1, data[start + 22]);
            Assert.Equal(0, data[start + 23]);
            data[start + 23] = 1;
        });
        using var stream = new MemoryStream(archive, writable: false);

        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ListSevenZip(stream));

        Assert.Contains("bind pair", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void EncryptedFileTableRequiresAKeyWhileClearFileTableCanBeListed() {
        using var clear = new MemoryStream(ReadFixture("encrypted-member.7z"), writable: false);
        Assert.Equal("notes/café.txt", Assert.Single(ArchiveFormatReader.ListSevenZip(clear)).RelativePath);
        using var encrypted = new MemoryStream(ReadFixture("encrypted-header.7z"), writable: false);
        Assert.False(Assert.Throws<ArchivePasswordException>(() => ArchiveFormatReader.ListSevenZip(encrypted)).PasswordSupplied);
    }

    [Fact]
    public void RejectsExcessiveAesKdfPowerBeforeShifting() {
        byte[] bytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZipAes", "hand-zero-power.7z"));
        RewriteNextHeader(bytes, (data, start) => {
            // Change the only property of the AES descriptor from zero rounds exponent to 32.
            byte[] descriptor = { 0x24, 0x06, 0xf1, 0x07, 0x01, 1, 0 };
            Assert.Equal(descriptor, data.Skip(start + 19).Take(descriptor.Length).ToArray());
            data[start + 25] = 32;
        });
        var exception = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            ArchiveFormatReader.ReadSevenZip(bytes, new ArchiveMemberReadOptions { Password = "Orbit!Fixture" }));
        Assert.Equal("MaxSevenZipAesKdfPower", exception.LimitName);
    }

    [Theory]
    [InlineData("MaxInputBytes")]
    [InlineData("MaxEntryCount")]
    [InlineData("MaxPathDepth")]
    [InlineData("MaxExpandedBytes")]
    [InlineData("MaxDecompressionWorkBytes")]
    public void AppliesLimitsEvenWhenOnlyOneSmallMemberIsSelected(string limit) {
        byte[] data = ReadFixture("solid-lzma2.7z");
        var options = new ArchiveMemberReadOptions { IncludeFile = path => path == "notes/café.txt" };
        switch (limit) {
            case "MaxInputBytes": options.MaxInputBytes = data.Length - 1; break;
            case "MaxEntryCount": options.MaxEntryCount = 5; break;
            case "MaxPathDepth": options.MaxPathDepth = 1; break;
            case "MaxExpandedBytes": options.MaxExpandedBytes = 1024 * 1024; break;
            case "MaxDecompressionWorkBytes": options.MaxDecompressionWorkBytes = 1024 * 1024; break;
        }
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveFormatReader.ReadSevenZip(data, options));
        Assert.Equal(limit, error.LimitName);
    }

    [Fact]
    public void ListingRejectsCopyWithDifferentPackedAndUnpackedSizes() {
        byte[] bytes = ReadFixture("stored.7z");
        RewriteNextHeader(bytes, (data, start) => {
            // The producer's first packed length is a three-byte integer in this plain header.
            Assert.Equal(0xc0, data[start + 6]);
            data[start + 7]--;
        });
        using var stream = new MemoryStream(bytes, writable: false);

        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ListSevenZip(stream));
        Assert.Contains("Copy coder", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ExtractionBoundsTheRetainedPathIndexBeforePublishingFiles() {
        using var fixture = new ArchiveFixtures();
        var error = Assert.Throws<OfficeInspectionResourceLimitException>(() => ArchiveExtractor.Extract(
            fixture.Package(ReadFixture("copy.7z")), fixture.Destination,
            new ArchiveExtractionOptions { MaxMetadataBytes = 100 }));

        // This fixture's header fits in 100 bytes, but the retained directory and file entries exceed the allowance.
        Assert.Equal("MaxMetadataBytes", error.LimitName);
        Assert.False(Directory.Exists(fixture.Destination));
    }

    [Fact]
    public void ChecksBothEncodedHeaderSubstreamsWhenThePresenceFlagIsNonzero() {
        byte[] bytes = ReadFixture("split-encoded-header.7z");
        using var good = new MemoryStream(bytes, writable: false);
        var list = ArchiveFormatReader.ListSevenZip(good);
        Assert.Contains(list, entry => entry.RelativePath == "notes/café.txt" && entry.Length == 23200);

        RewriteNextHeader(bytes, (data, start) => {
            // The second substream digest follows the producer's folder descriptor and a one-byte split.
            Assert.Equal(2, data[start + 40]);
            data[start + 45] ^= 1;
        });
        using var bad = new MemoryStream(bytes, writable: false);
        var error = Assert.Throws<ArchiveCorruptionException>(() => ArchiveFormatReader.ListSevenZip(bad));
        Assert.Contains("member checksum", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AnEmptySelectionStillObservesCancellationFromTheLastSelector() {
        byte[] bytes = ReadFixture("stored.7z");
        Assert.Empty(ArchiveFormatReader.ReadSevenZip(bytes, new ArchiveMemberReadOptions { IncludeFile = _ => false }));

        using var cancellation = new CancellationTokenSource();
        var options = new ArchiveMemberReadOptions {
            IncludeFile = _ => {
                cancellation.Cancel();
                return false;
            }
        };

        Assert.Throws<OperationCanceledException>(() => ArchiveFormatReader.ReadSevenZip(bytes, options, cancellation.Token));
    }

    private static string ContentHash(byte[] data) {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(data)).Replace("-", "").ToLowerInvariant();
    }

    internal static void RewriteNextHeader(byte[] bytes, Action<byte[], int> mutate) {
        using var stream = new MemoryStream(bytes);
        using var reader = new BinaryReader(stream);
        stream.Position = 12;
        int start = 32 + checked((int)reader.ReadUInt64());
        int length = checked((int)reader.ReadUInt64());
        mutate(bytes, start);
        using var writer = new BinaryWriter(stream);
        writer.Write(OfficeCrc32.Compute(bytes, start, length));
        stream.Position = 8;
        writer.Write(OfficeCrc32.Compute(bytes, 12, 20));
    }

    private static byte[] ReadFixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentSevenZip", name));
}
