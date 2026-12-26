namespace OfficeIMO.Archives.Tests;

public sealed class SevenZipArchiveWriterTests {
    [Fact]
    public void CopyWriterPreservesPortableNamesTimesAndBothKindsOfEmptyEntry() {
        var stamp = new DateTimeOffset(2024, 3, 14, 9, 26, 53, TimeSpan.Zero).AddTicks(1122);
        byte[] payload = Enumerable.Range(0, 70_001).Select(index => (byte)(index % 251)).ToArray();
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.Directory("tree/empty-dir/", stamp),
            ArchiveWriteEntry.File("tree/empty-file.txt", Array.Empty<byte>(), stamp),
            ArchiveWriteEntry.File("tree/café.bin", () => new MemoryStream(payload, writable: false), stamp, unixMode: 0x1E4)
        };

        using var first = new MemoryStream();
        using var second = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, first, entries, new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Stored });
        TestArchives.Write(ArchiveFormat.SevenZip, second, entries, new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Stored });
        Assert.Equal(first.ToArray(), second.ToArray());
        Assert.True(first.CanWrite);

        using var inspection = ArchiveReader.Open(first);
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
        ArchiveReader.Extract(first, fixtures.Destination, new() { UnixPermissions = ArchiveExtractionPermission.Execute });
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

    /// <summary>libarchive and SharpCompress reject a header without SubStreamsInfo, although the format marks it as optional.</summary>
    [Fact]
    public void IndependentFoldersStoreTheirDigestsInSubStreamsInfoAsSevenZipDoes() {
        byte[] encoded = Write(new[] { ArchiveWriteEntry.File("a", new byte[] { 65 }), ArchiveWriteEntry.File("b", new byte[] { 66 }) },
            new() { Compression = ArchiveCompression.Stored });
        byte[] streams = {
            0x01, 0x04, // Header, MainStreamsInfo
            0x06, 0, 2, 0x09, 1, 1, 0, // PackInfo: two one-byte streams
            0x07, 0x0b, 2, 0, 1, 1, 0, 1, 1, 0, 0x0c, 1, 1, 0, // UnPackInfo: two Copy folders without digests
            0x08, 0x0a, 1, 0x8b, 0x9e, 0xd9, 0xd3, 0x31, 0xcf, 0xd0, 0x4a, 0, // SubStreamsInfo: both CRC-32 values
            0
        };
        Assert.Equal(streams, encoded.Skip(32 + 2).Take(streams.Length));
    }

    [Fact]
    public void AnArchiveWithoutEntriesIsOnlyASignatureHeader() {
        byte[] encoded = Write(Array.Empty<ArchiveWriteEntry>(), new());
        Assert.Equal(32, encoded.Length);
        Assert.Empty(ArchiveFormatReader.ReadSevenZip(encoded));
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
        TestArchives.Write(ArchiveFormat.SevenZip, first, entries, options);
        TestArchives.Write(ArchiveFormat.SevenZip, repeated, entries, options);
        byte[] encoded = first.ToArray();
        Assert.Equal(encoded, repeated.ToArray());
        Assert.InRange(encoded.Length, 65536, 72000);
        Assert.Equal(0xe0, encoded[32]);
        int firstPacked = (encoded[35] << 8) + encoded[36] + 1;
        Assert.Equal(2, encoded[38 + firstPacked]);
        Assert.Equal(plain, Assert.Single(ArchiveFormatReader.ReadSevenZip(encoded)).Data);
    }

    [Theory]
    [MemberData(nameof(ArchiveDeflateEncoderTests.Levels), MemberType = typeof(ArchiveDeflateEncoderTests))]
    public void LzmaModesRoundTripAtEveryCompressionLevel(ArchiveCompressionLevel level) {
        byte[] plain = ArchiveDeflateEncoderTests.Sample("text");
        ArchiveWriteEntry[] entries = { ArchiveWriteEntry.File("zeros", Array.Empty<byte>()), ArchiveWriteEntry.File("text", plain) };
        foreach (ArchiveCompression method in new[] { ArchiveCompression.Lzma, ArchiveCompression.Lzma2 }) {
            using var encoded = new MemoryStream();
            TestArchives.Write(ArchiveFormat.SevenZip, encoded, entries, new SevenZipArchiveWriterOptions { Compression = method, CompressionLevel = level });
            var members = ArchiveFormatReader.ReadSevenZip(encoded.ToArray());
            Assert.Equal(plain, members.Single(member => member.RelativePath == "text").Data);
        }
    }

    [Theory]
    [InlineData(ArchiveCompression.Stored, false)]
    [InlineData(ArchiveCompression.Lzma, false)]
    [InlineData(ArchiveCompression.Lzma2, true)]
    public void CompressedHeadersRoundTripAndShrinkRepeatedNames(ArchiveCompression method, bool solid) {
        ArchiveWriteEntry[] entries = Enumerable.Range(0, 200)
            .Select(index => ArchiveWriteEntry.File($"reports/2026/quarterly/region-{index:D3}.txt", Encoding.ASCII.GetBytes("r" + index),
                new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero)))
            .Append(ArchiveWriteEntry.Directory("reports/empty")).ToArray();
        byte[] plain = Write(entries, new() { Compression = method, Solid = solid, CompressHeader = false });
        byte[] coded = Write(entries, new() { Compression = method, Solid = solid, CompressHeader = true });

        Assert.Equal(coded, Write(entries, new() { Compression = method, Solid = solid, CompressHeader = true }));
        Assert.True(coded.Length < plain.Length / 2, $"{coded.Length} bytes with a coded header, {plain.Length} without.");
        long nextHeader = 32 + BitConverter.ToInt64(coded, 12);
        Assert.Equal(0x17, coded[nextHeader]);
        var members = ArchiveFormatReader.ReadSevenZip(coded);
        Assert.Equal(200, members.Count);
        Assert.Equal(Encoding.ASCII.GetBytes("r57"), members.Single(member => member.RelativePath == "reports/2026/quarterly/region-057.txt").Data);
    }

    [Fact]
    public void StoredContentStopsAtTheOutputLimitWhenItIsAdded() {
        var content = new byte[4096];
        using ArchiveWriter stored = ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.SevenZip,
            new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Stored, MaxOutputBytes = 1024 });
        Assert.Equal(nameof(OfficeOutputOptions.MaxOutputBytes), Assert.Throws<OfficeLimitExceededException>(() =>
            stored.Add(ArchiveWriteEntry.File("large.bin", content))).LimitName);

        // Only the coded size counts when the content is compressed.
        using var output = new MemoryStream();
        using (ArchiveWriter coded = ArchiveWriter.Create(output, ArchiveFormat.SevenZip,
                   new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Lzma2, MaxOutputBytes = 1024, LeaveOpen = true }))
            coded.Add(ArchiveWriteEntry.File("large.bin", content));
        using ArchiveReader reader = ArchiveReader.Open(output);
        Assert.Equal(content.Length, Assert.Single(reader.Entries).Length);
    }

    private static byte[] Write(ArchiveWriteEntry[] entries, SevenZipArchiveWriterOptions options) {
        using var output = new MemoryStream();
        TestArchives.Write(ArchiveFormat.SevenZip, output, entries, options);
        return output.ToArray();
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
        Assert.Throws<IOException>(() => TestArchives.Write(ArchiveFormat.SevenZip, destination, entries, options));
        Assert.Equal(new byte[] { 42 }, destination.ToArray());

        using var fixtures = new ArchiveFixtures();
        Assert.Throws<IOException>(() => TestArchives.Write(ArchiveFormat.SevenZip, fixtures.Destination, entries, options));
        Assert.False(File.Exists(fixtures.Destination));
        Assert.Empty(Directory.EnumerateFileSystemEntries(fixtures.Root));
    }
}
