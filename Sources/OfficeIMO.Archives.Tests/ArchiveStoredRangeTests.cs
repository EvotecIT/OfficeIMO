namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveStoredRangeTests {
    public static TheoryData<string> StoredFormats() => new() { "tar", "ar", "iso", "cpio" };

    private static ArchiveFormat Format(string name) => name switch {
        "tar" => ArchiveFormat.Tar, "ar" => ArchiveFormat.Ar, "cpio" => ArchiveFormat.Cpio, _ => ArchiveFormat.Iso9660
    };

    [Theory]
    [MemberData(nameof(StoredFormats))]
    public void StoredMembersAreReadInPlaceAndOutliveTheReader(string name) {
        // Larger than the in-memory spill threshold, with no temporary storage allowed: only an in-place read can return it.
        byte[] payload = new byte[9 * 1024 * 1024];
        new Random(11).NextBytes(payload);
        using var archive = new MemoryStream();
        TestArchives.Write(Format(name), archive, new[] { ArchiveWriteEntry.File("data.bin", payload) });
        archive.Position = 0;

        Stream content;
        using (ArchiveReader reader = ArchiveReader.Open(archive, new ArchiveReaderOptions {
            MaxTemporaryBytes = 0, MaxEntryBytes = payload.Length, MaxExpandedBytes = payload.Length
        })) {
            content = reader.OpenRead(Assert.Single(reader.Entries, entry => entry.Kind == ArchiveEntryKind.File).Ordinal);
            Assert.Equal(payload.Length, reader.ReadBytes);
        }

        using (content) {
            Assert.Equal(payload.Length, content.Length);
            content.Position = payload.Length - 16;
            var tail = new byte[16];
            Assert.Equal(16, content.Read(tail, 0, tail.Length));
            Assert.Equal(payload.AsSpan(payload.Length - 16).ToArray(), tail);
            content.Position = 0;
            using var copy = new MemoryStream();
            content.CopyTo(copy);
            Assert.Equal(payload, copy.ToArray());
        }
    }

    [Fact]
    public void GroupedMemoryReadsKeepTheirBytesInsteadOfTheSnapshot() {
        using var archive = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] {
            ArchiveWriteEntry.File("a.txt", Encoding.ASCII.GetBytes("first")),
            ArchiveWriteEntry.File("b.txt", Encoding.ASCII.GetBytes("second"))
        });
        archive.Position = 0;
        using ArchiveReader reader = ArchiveReader.Open(archive);

        using ArchiveReadBatch batch = reader.ReadMembers(new[] { 0, 1 }, long.MaxValue, ArchiveMemberStorage.Memory);

        Assert.All(batch.Members, member => Assert.IsNotType<ArchiveRangeStream>(member.Content));
        using var second = new StreamReader(batch.Members[1].Content);
        Assert.Equal("second", second.ReadToEnd());
    }

    [Theory]
    [MemberData(nameof(ArchiveWriterContractTests.Formats), MemberType = typeof(ArchiveWriterContractTests))]
    public void TrustedInputLimitsOpenReadAndExtractEveryWritableFormat(string name) {
        using var fixture = new ArchiveFixtures();
        byte[] payload = Encoding.UTF8.GetBytes("trusted\n");
        ArchiveFormat format = ArchiveWriterContractTests.FormatOf(name);
        string path = Path.Combine(fixture.Root, "trusted." + name);
        TestArchives.Write(format, path, new[] { ArchiveWriteEntry.File("a.txt", payload) });

        var options = new ArchiveExtractionOptions();
        options.UseTrustedInputLimits();
        using (ArchiveReader reader = ArchiveReader.Open(path, options)) {
            using Stream content = reader.OpenRead(Assert.Single(reader.Entries).Ordinal);
            using var copy = new MemoryStream();
            content.CopyTo(copy);
            Assert.Equal(payload, copy.ToArray());
        }
        ArchiveExtractionResult result = ArchiveReader.Extract(path, fixture.Destination, options);

        Assert.Equal("a.txt", Assert.Single(result.Files).RelativePath);
        Assert.Equal(long.MaxValue, options.MaxEntryBytes);
        Assert.Equal(64, options.MaxPathDepth);
    }
}
