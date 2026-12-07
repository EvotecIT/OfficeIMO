namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipArchiveWriterTests {
    [Fact]
    public void CopyWriterPreservesPortableNamesTimesAndBothKindsOfEmptyEntry() {
        var stamp = new DateTimeOffset(2024, 3, 14, 9, 26, 53, TimeSpan.Zero).AddTicks(1122);
        byte[] payload = Enumerable.Range(0, 70_001).Select(index => (byte)(index % 251)).ToArray();
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.Directory("tree/empty-dir/", stamp),
            ArchiveWriteEntry.File("tree/empty-file.txt", Array.Empty<byte>(), stamp),
            ArchiveWriteEntry.File("tree/café.bin", () => new MemoryStream(payload, writable: false), stamp, unixExecuteBits: 0x40)
        };

        using var first = new MemoryStream();
        using var second = new MemoryStream();
        SevenZipArchiveWriter.Create(first, entries);
        SevenZipArchiveWriter.Create(second, entries);
        Assert.Equal(first.ToArray(), second.ToArray());
        Assert.True(first.CanWrite);

        using var inspection = ArchiveInspector.Open(first);
        Assert.Equal(ArchiveFormat.SevenZip, inspection.Format);
        Assert.Collection(inspection.Entries,
            entry => {
                Assert.Equal("tree/empty-dir", entry.RawName);
                Assert.Equal(ArchiveEntryKind.Directory, entry.Kind);
            },
            entry => {
                Assert.Equal("tree/empty-file.txt", entry.RawName);
                Assert.Equal(ArchiveEntryKind.File, entry.Kind);
                Assert.Equal(0, entry.Length);
            },
            entry => {
                Assert.Equal("tree/café.bin", entry.RawName);
                Assert.Equal(ArchiveCompression.Stored, entry.Compression);
                Assert.Equal(0x1e4, entry.UnixMode);
            });
        Assert.All(inspection.Entries, entry => Assert.Equal(stamp, entry.LastWriteTime));
        Assert.Equal(ArchiveIntegrityChecks.Structure | ArchiveIntegrityChecks.Checksum,
            Assert.Single(inspection.Verify(new[] { 2 }).Members).IntegrityChecks);
        using var actual = new MemoryStream();
        inspection.CopyTo(2, actual);
        Assert.Equal(payload, actual.ToArray());

        using var fixtures = new ArchiveFixtures();
        first.Position = 0;
        ArchiveExtractor.Extract(first, fixtures.Destination, new() { RestoreUnixExecutePermissions = true });
        string emptyDirectory = Path.Combine(fixtures.Destination, "tree", "empty-dir");
        string file = Path.Combine(fixtures.Destination, "tree", "café.bin");
        Assert.True(Directory.Exists(emptyDirectory));
        Assert.Equal(stamp.ToUnixTimeSeconds(), new DateTimeOffset(Directory.GetLastWriteTimeUtc(emptyDirectory)).ToUnixTimeSeconds());
        Assert.Equal(stamp.ToUnixTimeSeconds(), new DateTimeOffset(File.GetLastWriteTimeUtc(file)).ToUnixTimeSeconds());
#if NET6_0_OR_GREATER
        if (!OperatingSystem.IsWindows())
            Assert.True((File.GetUnixFileMode(file) & UnixFileMode.UserExecute) != 0);
#endif
    }

    [Fact]
    public void Lzma2WriterUsesCompressedAndStoredChunksWithDeterministicBytes() {
        byte[] plain = new byte[3 * 65536 + 333];
        var noise = new Random(463);
        noise.NextBytes(plain);
        for (int index = 0; index < 65536; index++) plain[index] = (byte)(index % 199);
        for (int index = 2 * 65536; index < plain.Length; index++) plain[index] = (byte)(index % 71);
        ArchiveWriteEntry[] entries = { ArchiveWriteEntry.File("mixed.bin", plain) };
        var options = new SevenZipArchiveWriterOptions {
            Compression = ArchiveCompression.Lzma2,
            CompressionLevel = ArchiveCompressionLevel.Fastest
        };
        using var first = new MemoryStream();
        using var repeated = new MemoryStream();
        SevenZipArchiveWriter.Create(first, entries, options);
        SevenZipArchiveWriter.Create(repeated, entries, options);
        byte[] encoded = first.ToArray();
        Assert.Equal(encoded, repeated.ToArray());
        Assert.InRange(encoded.Length, 65536, 72000);
        Assert.Equal(0xe0, encoded[32]);
        int firstPacked = (encoded[35] << 8) + encoded[36] + 1;
        Assert.Equal(2, encoded[38 + firstPacked]);
        Assert.Equal(plain, Assert.Single(ArchiveReader.ReadSevenZip(encoded)).Data);
    }

    [Theory]
    [MemberData(nameof(ArchiveDeflateEncoderTests.Levels), MemberType = typeof(ArchiveDeflateEncoderTests))]
    public void LzmaModesRoundTripAtEveryCompressionLevel(ArchiveCompressionLevel level) {
        byte[] plain = ArchiveDeflateEncoderTests.Sample("text");
        ArchiveWriteEntry[] entries = { ArchiveWriteEntry.File("zeros", Array.Empty<byte>()), ArchiveWriteEntry.File("text", plain) };
        foreach (ArchiveCompression method in new[] { ArchiveCompression.Lzma, ArchiveCompression.Lzma2 }) {
            using var encoded = new MemoryStream();
            SevenZipArchiveWriter.Create(encoded, entries, new() { Compression = method, CompressionLevel = level });
            var members = ArchiveReader.ReadSevenZip(encoded.ToArray());
            Assert.Equal(plain, members.Single(member => member.RelativePath == "text").Data);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FailedEntrySourceLeavesBothDestinationsUnpublished(bool solid) {
        var options = new SevenZipArchiveWriterOptions {
            Solid = solid,
            Compression = solid ? ArchiveCompression.Lzma2 : ArchiveCompression.Stored
        };
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.File("first.txt", new byte[] { 35 }),
            ArchiveWriteEntry.File("missing.txt", () => throw new IOException("Source unavailable."))
        };
        using var destination = new MemoryStream();
        destination.WriteByte(42);
        Assert.Throws<IOException>(() => SevenZipArchiveWriter.Create(destination, entries, options));
        Assert.Equal(new byte[] { 42 }, destination.ToArray());

        using var fixtures = new ArchiveFixtures();
        Assert.Throws<IOException>(() => SevenZipArchiveWriter.Create(fixtures.Destination, entries, options));
        Assert.False(File.Exists(fixtures.Destination));
        Assert.Empty(Directory.EnumerateFileSystemEntries(fixtures.Root));
    }
}
