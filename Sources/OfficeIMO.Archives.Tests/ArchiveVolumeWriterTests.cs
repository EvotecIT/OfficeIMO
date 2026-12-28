using System.IO.Compression;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveVolumeWriterTests {
    private const long VolumeSize = ArchiveWriterOptions.MinimumVolumeSize;

    internal static ArchiveWriteEntry[] Entries() {
        var random = new Random(4242);
        byte[] Noise(int length) { var bytes = new byte[length]; random.NextBytes(bytes); return bytes; }
        return new[] {
            ArchiveWriteEntry.Directory("data"),
            ArchiveWriteEntry.File("data/a.bin", Noise(150_000)),
            ArchiveWriteEntry.File("data/b.bin", Noise(10)),
            ArchiveWriteEntry.File("data/c.bin", Noise(90_000)),
            ArchiveWriteEntry.File("notes.txt", Encoding.UTF8.GetBytes("Split across volumes.\n"))
        };
    }

    [Theory]
    [InlineData(ArchiveCompression.Stored, false)]
    [InlineData(ArchiveCompression.Deflate, true)]
    public void SplitZipVolumesKeepEveryHeaderWholeAndReadAsOneArchive(ArchiveCompression compression, bool descriptors) {
        using var fixture = new ArchiveFixtures();
        string target = Path.Combine(fixture.Root, "set.zip");
        OfficeConversionReport report = TestArchives.Write(ArchiveFormat.Zip, target, Entries(),
            new ZipArchiveWriterOptions { Compression = compression, DataDescriptors = descriptors, VolumeSize = VolumeSize });

        string[] volumes = Directory.GetFiles(fixture.Root, "set.*").OrderBy(path => path.EndsWith(".zip", StringComparison.Ordinal))
            .ThenBy(path => path, StringComparer.Ordinal).ToArray();
        Assert.True(volumes.Length > 2);
        Assert.Equal(volumes, report.OutputFiles);
        Assert.Equal(Entries().Length, report.ItemsWritten);
        Assert.Equal(Enumerable.Range(1, volumes.Length - 1).Select(index => "set.z" + index.ToString("D2")).Append("set.zip"),
            volumes.Select(Path.GetFileName));
        Assert.All(volumes, volume => Assert.InRange(new FileInfo(volume).Length, 1, VolumeSize));
        Assert.Equal(new byte[] { 0x50, 0x4b, 0x07, 0x08 }, File.ReadAllBytes(volumes[0]).Take(4));

        AssertRoundTrip(fixture, volumes);
        // The last volume alone is one part of a set, not a damaged archive.
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(target));
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(target, Path.Combine(fixture.Root, "single")));
    }

    [Fact]
    public void SplitZipThatFitsOneVolumeIsAnOrdinaryZipWithTheSingleSegmentMarker() {
        using var fixture = new ArchiveFixtures();
        string target = Path.Combine(fixture.Root, "small.zip");
        TestArchives.Write(ArchiveFormat.Zip, target, new[] { ArchiveWriteEntry.File("a.txt", new byte[] { 65 }) },
            new ArchiveWriterOptions { VolumeSize = VolumeSize });

        Assert.Equal(new[] { "small.zip" }, Directory.GetFiles(fixture.Root).Select(Path.GetFileName));
        Assert.Equal(new byte[] { 0x50, 0x4b, 0x30, 0x30 }, File.ReadAllBytes(target).Take(4));
        using var runtime = ZipFile.OpenRead(target);
        using var reader = new StreamReader(runtime.GetEntry("a.txt")!.Open());
        Assert.Equal("A", reader.ReadToEnd());
    }

    [Theory]
    [InlineData("set.tar.gz", ArchiveContainer.Tar, ArchiveCompression.GZip)]
    [InlineData("set.7z", ArchiveContainer.SevenZip, ArchiveCompression.Stored)]
    [InlineData("set.cpio", ArchiveContainer.Cpio, ArchiveCompression.Stored)]
    [InlineData("set.cab", ArchiveContainer.Cab, ArchiveCompression.Stored)]
    public void OtherFormatsAreCutIntoNumberedSlicesThatTheReadersJoin(string name, ArchiveContainer container, ArchiveCompression compression) {
        using var fixture = new ArchiveFixtures();
        string target = Path.Combine(fixture.Root, name);
        // A cabinet holds files only; its slices start with the cabinet signature but are not cabinet volumes.
        TestArchives.Write(new ArchiveFormat(container, compression), target,
            Entries().Where(entry => container != ArchiveContainer.Cab || !entry.IsDirectory), new ArchiveWriterOptions { VolumeSize = VolumeSize });

        string[] slices = Directory.GetFiles(fixture.Root, name + ".*").OrderBy(path => path, StringComparer.Ordinal).ToArray();
        Assert.Equal(Enumerable.Range(1, slices.Length).Select(index => name + "." + index.ToString("D3")), slices.Select(Path.GetFileName));
        Assert.True(slices.Length > 1);
        Assert.All(slices.Take(slices.Length - 1), slice => Assert.Equal(VolumeSize, new FileInfo(slice).Length));
        Assert.False(File.Exists(target));

        // The first slice alone finds its siblings; an explicit list reads the same set.
        AssertRoundTrip(fixture, new[] { slices[0] });
        using ArchiveReader first = ArchiveReader.Open(slices[0]);
        Assert.Contains(first.Entries, entry => entry.Path == "notes.txt");
        ArchiveReader.Extract(slices[0], Path.Combine(fixture.Root, "single"));
        Assert.True(File.Exists(Path.Combine(fixture.Root, "single", "notes.txt")));
        using var listed = ArchiveReader.Open(slices);
        Assert.Equal(4, listed.Entries.Count(entry => entry.Kind == ArchiveEntryKind.File));
        Assert.Equal(4, ArchiveReader.Extract(slices, Path.Combine(fixture.Root, "listed")).Files.Count);
        // Streams that cannot seek have no length to compare, and still read as one archive.
        var streams = slices.Select(slice => (Stream)new PackageContainerWriterTests.NonSeekablePayload(File.ReadAllBytes(slice))).ToList();
        try {
            Assert.Equal(4, ArchiveReader.Extract(streams, Path.Combine(fixture.Root, "streamed")).Files.Count);
        } finally { streams.ForEach(stream => stream.Dispose()); }
    }

    [Fact]
    public void VolumesNeedAPathAndRefuseToReplaceExistingFiles() {
        Assert.Throws<ArgumentException>(() => ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.Tar,
            new ArchiveWriterOptions { VolumeSize = VolumeSize }));
        Assert.Throws<ArgumentOutOfRangeException>(() => new ArchiveWriterOptions { VolumeSize = VolumeSize - 1 }.Validate());

        using var fixture = new ArchiveFixtures();
        string target = Path.Combine(fixture.Root, "set.zip");
        File.WriteAllBytes(Path.Combine(fixture.Root, "set.z01"), new byte[] { 1 });
        Assert.Throws<IOException>(() => ArchiveWriter.Create(target, ArchiveFormat.Zip, new ArchiveWriterOptions { VolumeSize = VolumeSize }));
    }

    private static void AssertRoundTrip(ArchiveFixtures fixture, IReadOnlyList<string> volumes) {
        ArchiveWriteEntry[] expected = Entries();
        using (ArchiveReader reader = ArchiveReader.Open(volumes)) {
            foreach (ArchiveWriteEntry entry in expected.Where(entry => !entry.IsDirectory)) {
                ArchiveEntry member = reader.Entries.Single(item => item.Path == entry.Path);
                using var content = new MemoryStream();
                reader.CopyTo(member.Ordinal, content);
                using Stream source = OpenContent(entry);
                using var original = new MemoryStream();
                source.CopyTo(original);
                Assert.Equal(original.ToArray(), content.ToArray());
            }
        }
        var result = ArchiveReader.Extract(volumes, fixture.Destination);
        Assert.Equal(4, result.Files.Count);
        Assert.Equal(150_000, new FileInfo(Path.Combine(fixture.Destination, "data", "a.bin")).Length);
    }

    private static Stream OpenContent(ArchiveWriteEntry entry) {
        using var archive = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Tar, archive, new[] { entry });
        archive.Position = 0;
        return new MemoryStream(Assert.Single(ArchiveFormatReader.ReadTar(archive)).Data);
    }
}
