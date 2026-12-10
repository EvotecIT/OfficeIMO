namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveReaderStreamingTests {
    private static byte[] Pattern(int length, int seed) {
        var bytes = new byte[length];
        new Random(seed).NextBytes(bytes);
        return bytes;
    }

    private static byte[] Archive(ArchiveFormat format, params ArchiveWriteEntry[] entries) {
        using var output = new MemoryStream();
        TestArchives.Write(format, output, entries);
        return output.ToArray();
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EnumerateReadsMembersForwardFromANonSeekableStream(bool compressed) {
        byte[] first = Pattern(200_000, 1), second = Pattern(70_001, 2);
        byte[] archive = Archive(compressed ? ArchiveFormat.TarGZip : ArchiveFormat.Tar,
            ArchiveWriteEntry.Directory("docs"),
            ArchiveWriteEntry.File("docs/first.bin", first),
            ArchiveWriteEntry.File("skipped.bin", Pattern(5000, 3)),
            ArchiveWriteEntry.File("second.bin", second));

        var seen = new List<string>();
        var contents = new Dictionary<string, byte[]>();
        using var source = new ZipArchiveWriterTests.NonSeekableStream(archive);
        foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(source)) {
            seen.Add(item.Entry.Path);
            if (item.Entry.Kind != ArchiveEntryKind.File || item.Entry.Path == "skipped.bin") continue;
            using Stream content = item.OpenRead();
            using var copy = new MemoryStream();
            content.CopyTo(copy);
            contents[item.Entry.Path] = copy.ToArray();
        }

        Assert.Equal(new[] { "docs", "docs/first.bin", "skipped.bin", "second.bin" }, seen);
        Assert.Equal(first, contents["docs/first.bin"]);
        Assert.Equal(second, contents["second.bin"]);
    }

    [Fact]
    public void EnumeratedMembersCannotBeOpenedAfterTheEnumerationMovesOn() {
        byte[] archive = Archive(ArchiveFormat.Tar, ArchiveWriteEntry.File("a.txt", new byte[] { 1 }), ArchiveWriteEntry.File("b.txt", new byte[] { 2 }));
        using var source = new ZipArchiveWriterTests.NonSeekableStream(archive);
        List<ArchiveStreamEntry> all = ArchiveReader.Enumerate(source).ToList();
        Assert.Throws<InvalidOperationException>(() => all[0].OpenRead());
    }

    [Fact]
    public void EnumerateReportsTruncatedTarStreams() {
        byte[] archive = Archive(ArchiveFormat.Tar, ArchiveWriteEntry.File("a.bin", Pattern(4096, 4)), ArchiveWriteEntry.File("b.bin", Pattern(4096, 5)));
        byte[] truncated = archive.AsSpan(0, 512 + 4096 + 512 + 1000).ToArray();
        using var source = new ZipArchiveWriterTests.NonSeekableStream(truncated);
        Assert.Throws<ArchiveCorruptionException>(() => {
            foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(source)) { }
        });
    }

    [Fact]
    public void LargeMembersAreReadThroughPrivateStorageWithTheSameContent() {
        byte[] large = Pattern(9 * 1024 * 1024, 6);
        byte[] archive = Archive(ArchiveFormat.Zip, ArchiveWriteEntry.File("large.bin", large));
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(archive));
        using Stream content = reader.OpenRead(0);
        Assert.False(content.CanWrite);
        Assert.Equal(large.Length, content.Length);
        using var copy = new MemoryStream();
        content.CopyTo(copy);
        Assert.Equal(large, copy.ToArray());
    }

    [Fact]
    public async Task AsyncOpenExtractAndCopyMatchTheirSynchronousForms() {
        byte[] payload = Pattern(150_000, 7);
        byte[] archive = Archive(ArchiveFormat.SevenZip, ArchiveWriteEntry.File("data/a.bin", payload));

        using (ArchiveReader reader = await ArchiveReader.OpenAsync(new ZipArchiveWriterTests.NonSeekableStream(archive))) {
            using var copy = new MemoryStream();
            await reader.CopyToAsync(0, copy);
            Assert.Equal(payload, copy.ToArray());
        }

        using var fixture = new ArchiveFixtures();
        var reports = new List<ArchiveProgress>();
        ArchiveExtractionResult result = await ArchiveReader.ExtractAsync(new ZipArchiveWriterTests.NonSeekableStream(archive),
            fixture.Destination, new ArchiveExtractionOptions { Progress = new SynchronousProgress(reports.Add) });
        Assert.Equal(payload, File.ReadAllBytes(Path.Combine(fixture.Destination, "data", "a.bin")));
        Assert.Equal("data/a.bin", Assert.Single(result.Files).RelativePath);
        ArchiveProgress last = Assert.Single(reports);
        Assert.Equal((1, payload.LongLength), (last.EntriesProcessed, last.BytesProcessed));
    }

    [Fact]
    public async Task AsyncStagingHonoursTheInputLimit() {
        byte[] archive = Archive(ArchiveFormat.Zip, ArchiveWriteEntry.File("a.bin", Pattern(10_000, 8)));
        await Assert.ThrowsAsync<OfficeInspectionResourceLimitException>(() =>
            ArchiveReader.OpenAsync(new ZipArchiveWriterTests.NonSeekableStream(archive), new ArchiveReaderOptions { MaxInputBytes = 1000 }));
    }

    private sealed class SynchronousProgress(Action<ArchiveProgress> report) : IProgress<ArchiveProgress> {
        public void Report(ArchiveProgress value) => report(value);
    }
}
