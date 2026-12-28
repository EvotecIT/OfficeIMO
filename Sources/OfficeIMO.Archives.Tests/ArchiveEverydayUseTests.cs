using System.Text;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveEverydayUseTests {
    [Theory]
    [InlineData("docs/readme.txt", 1)]
    [InlineData(@"docs\readme.txt", 1)]
    [InlineData("./docs/readme.txt", 1)]
    [InlineData("docs/README.txt", 2)]
    [InlineData("docs", 0)]
    [InlineData("docs/", 0)]
    [InlineData("docs/Readme.txt", null)]
    [InlineData("docs/readme.txt/", null)]
    [InlineData("readme.txt", null)]
    public void FindsAMemberByItsPath(string path, int? ordinal) {
        using MemoryStream input = NativeZip(("docs/", ""), ("docs/readme.txt", "lower"), ("docs/README.txt", "upper"));
        using ArchiveReader reader = ArchiveReader.Open(input);
        Assert.Equal(ordinal, reader.FindEntry(path)?.Ordinal);
    }

    [Theory]
    [InlineData(nameof(ArchiveFormat.TarGZip))]
    [InlineData(nameof(ArchiveFormat.SevenZip))]
    [InlineData(nameof(ArchiveFormat.Cpio))]
    public void FindsAFolderHoweverTheFormatStoresIt(string format) {
        using MemoryStream input = Archive(ArchiveFormat.Parse(format), ArchiveWriteEntry.Directory("docs"), Text("docs/readme.txt", "content"));
        using ArchiveReader reader = ArchiveReader.Open(input);
        Assert.True(reader.FindEntry("docs")!.IsDirectory);
        Assert.Same(reader.FindEntry("docs"), reader.FindEntry("docs/"));
        Assert.False(reader.FindEntry("docs/readme.txt")!.IsDirectory);
    }

    [Fact]
    public void ReadsAMemberByItsPathAndNamesAMissingOne() {
        using MemoryStream input = Archive(ArchiveFormat.Zip, Text("docs/readme.txt", "content"));
        using ArchiveReader reader = ArchiveReader.Open(input);
        using (var text = new StreamReader(reader.OpenRead("docs/readme.txt"))) Assert.Equal("content", text.ReadToEnd());
        Assert.Equal("missing.txt", Assert.Throws<FileNotFoundException>(() => reader.OpenRead("missing.txt")).FileName);
    }

    [Fact]
    public void RefusesToGuessBetweenMembersWithTheSamePath() {
        using MemoryStream input = NativeZip(("same.txt", "first"), ("same.txt", "second"));
        using ArchiveReader reader = ArchiveReader.Open(input);
        Assert.Throws<InvalidOperationException>(() => reader.FindEntry("same.txt"));
        Assert.Throws<InvalidOperationException>(() => reader.OpenRead("same.txt"));
        using var second = new StreamReader(reader.OpenRead(1));
        Assert.Equal("second", second.ReadToEnd());
    }

    [Fact]
    public void CreatesAnArchiveFromAFolderThatAlsoHoldsTheArchive() {
        using var fixture = new ArchiveFixtures();
        string source = Path.Combine(fixture.Root, "source"), archive = Path.Combine(source, "backup.tar.gz");
        Directory.CreateDirectory(Path.Combine(source, "empty"));
        File.WriteAllText(Path.Combine(source, "b.txt"), "b");
        File.WriteAllText(archive, "an earlier backup");

        OfficeConversionReport report = ArchiveWriter.CreateFromDirectory(source, archive);

        Assert.Equal(archive, report.OutputPath);
        Assert.Equal(2, report.ItemsWritten);
        using ArchiveReader reader = ArchiveReader.Open(archive);
        Assert.Equal(ArchiveFormat.TarGZip, reader.Format);
        Assert.Equal(new[] { "b.txt", "empty" }, reader.Entries.Select(entry => entry.Path));
    }

    [Fact]
    public void ArchivesAFolderInAFormatWithoutFolderRecords() {
        using var fixture = new ArchiveFixtures();
        string source = Path.Combine(fixture.Root, "source"), archive = Path.Combine(fixture.Root, "source.cab");
        Directory.CreateDirectory(Path.Combine(source, "docs"));
        File.WriteAllText(Path.Combine(source, "docs", "readme.txt"), "content");
        ArchiveWriter.CreateFromDirectory(source, archive);
        using ArchiveReader reader = ArchiveReader.Open(archive);
        using var text = new StreamReader(reader.OpenRead("docs/readme.txt"));
        Assert.Equal("content", text.ReadToEnd());
    }

    [Fact]
    public void ADestinationSpelledInAnotherCaseIsLeftOutWhereCaseIsIgnored() {
        using var fixture = new ArchiveFixtures();
        string source = Path.Combine(fixture.Root, "source"), archive = Path.Combine(source, "BACKUP.zip");
        Directory.CreateDirectory(source);
        File.WriteAllText(Path.Combine(source, "a.txt"), "a");
        File.WriteAllText(Path.Combine(source, "backup.zip"), "an earlier backup");
        bool sameFile = File.Exists(archive);
        ArchiveWriter.CreateFromDirectory(source, archive);
        using ArchiveReader reader = ArchiveReader.Open(archive);
        Assert.Equal(sameFile ? new[] { "a.txt" } : new[] { "a.txt", "backup.zip" }, reader.Entries.Select(entry => entry.Path));
    }

    [Fact]
    public void AFailedFolderArchiveKeepsTheEarlierOne() {
        using var fixture = new ArchiveFixtures();
        string source = Path.Combine(fixture.Root, "source"), archive = Path.Combine(fixture.Root, "backup.zip");
        Directory.CreateDirectory(source);
        File.WriteAllBytes(Path.Combine(source, "large.bin"), new byte[4096]);
        File.WriteAllText(archive, "earlier");

        Assert.Throws<OfficeLimitExceededException>(() => ArchiveWriter.CreateFromDirectory(source, archive,
            options: new ZipArchiveWriterOptions { Compression = ArchiveCompression.Stored, MaxOutputBytes = 1024 }));
        Assert.Throws<ArgumentException>(() => ArchiveWriter.CreateFromDirectory(source, Path.Combine(fixture.Root, "backup.data")));

        Assert.Equal("earlier", File.ReadAllText(archive));
        Assert.Equal(new[] { archive }, Directory.GetFiles(fixture.Root, "backup*"));
    }

    [Fact]
    public void SevenZipArchivesAreCompressedByDefault() {
        ArchiveWriteEntry[] files = Enumerable.Range(0, 20)
            .Select(index => Text($"{index}.txt", string.Concat(Enumerable.Repeat($"line {index} of a report\r\n", 200)))).ToArray();
        using MemoryStream archive = Archive(ArchiveFormat.SevenZip, files);
        using ArchiveReader reader = ArchiveReader.Open(archive);
        Assert.True(archive.Length * 10 < reader.Entries.Sum(entry => entry.Length), $"The archive takes {archive.Length} bytes.");
        Assert.All(reader.Verify().Members, member => Assert.Equal(ArchiveVerificationStatus.Verified, member.Status));
    }

    [Fact]
    public void APrefixedZipStaysAZipWhenItHoldsA7zFile() {
        using MemoryStream inner = Archive(ArchiveFormat.SevenZip, Text("inner.txt", "inner"));
        using MemoryStream zip = Archive(ArchiveFormat.Zip,
            ArchiveWriteEntry.File("inner.7z", inner.ToArray(), compression: ArchiveCompression.Stored));
        byte[] prefixed = Encoding.ASCII.GetBytes("#!/bin/sh\nexit 0\n").Concat(zip.ToArray()).ToArray();

        var refused = Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(new MemoryStream(prefixed)));
        Assert.Contains("ArchiveReaderOptions.MaxPrefixBytes", refused.Message);
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(prefixed), new ArchiveReaderOptions { MaxPrefixBytes = 64 * 1024 });

        Assert.Equal(ArchiveFormat.Zip, reader.Format);
        Assert.Equal("inner.7z", Assert.Single(reader.Entries).Path);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(ushort.MaxValue)]
    public void TheLastPartOfASplitZip64IsRecognizedWhateverItsCommentLength(int comment) {
        using var part = new MemoryStream();
        using var writer = new BinaryWriter(part);
        writer.Write(new byte[64]); // the end of a member that starts in an earlier part
        writer.Write(0x07064b50u); writer.Write(1u); writer.Write(0ul); writer.Write(2u);
        writer.Write(0x06054b50u); writer.Write(ulong.MaxValue); writer.Write(ulong.MaxValue); writer.Write((ushort)comment);
        writer.Write(new byte[comment]);

        var error = Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(new MemoryStream(part.ToArray())));

        Assert.DoesNotContain("MaxPrefixBytes", error.Message);
        Assert.Contains("ArchiveReader.Open", error.Message);
    }

#if NET8_0_OR_GREATER
    [Fact]
    [Trait("Category", "Performance")]
    public void ExtractingManySmallZipMembersReusesItsBuffers() {
        const int count = 200;
        byte[] content = Encoding.ASCII.GetBytes(string.Concat(Enumerable.Range(0, 2000).Select(index => $"line {index}\n")));
        using MemoryStream archive = Archive(ArchiveFormat.Zip,
            Enumerable.Range(0, count).Select(index => ArchiveWriteEntry.File($"{index}.txt", content)).ToArray());
        using var fixture = new ArchiveFixtures();
        ArchiveReader.Extract(archive, Path.Combine(fixture.Root, "warm-up"));
        archive.Position = 0;

        long before = GC.GetAllocatedBytesForCurrentThread();
        ArchiveReader.Extract(archive, fixture.Destination);
        long perMember = (GC.GetAllocatedBytesForCurrentThread() - before) / count;

        // Members used to allocate a copy buffer of 80 KB and a decoder window each.
        Assert.True(perMember < 30_000, $"Each member allocated {perMember} bytes.");
    }
#endif

    // The writer refuses repeated names and names that differ only by case.
    private static MemoryStream NativeZip(params (string Path, string Content)[] entries) {
        var output = new MemoryStream();
        using (var zip = new System.IO.Compression.ZipArchive(output, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (var (path, content) in entries) {
                using var text = new StreamWriter(zip.CreateEntry(path).Open());
                text.Write(content);
            }
        }
        output.Position = 0;
        return output;
    }

    private static ArchiveWriteEntry Text(string path, string content) => ArchiveWriteEntry.File(path, Encoding.UTF8.GetBytes(content));

    private static MemoryStream Archive(ArchiveFormat format, params ArchiveWriteEntry[] entries) {
        var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, format)) {
            foreach (ArchiveWriteEntry entry in entries) writer.Add(entry);
            writer.Complete();
        }
        output.Position = 0;
        return output;
    }
}
