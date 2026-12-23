using System.Runtime.InteropServices;
using OfficeIMO.Archives.Compression;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Archives.Tests;

/// <summary>Members that lie uncompressed in a snapshot or in staging can be handed out without a copy of their own.</summary>
public sealed class ArchiveStoredReadTests {
    // Neighbours of many sizes, around the 64 KiB and 1 MiB pieces that staging is made of. All of them pass 8 MiB, where
    // staging moves to a temporary file; without the last ones they stay below it.
    private static readonly int[] Sizes = { 0, 1, 511, 512, 513, 65023, 65536, 65537, 300_000, 1_048_064, 1_048_577, 2_500_000 };

    [Theory]
    [InlineData("zip", 0)]
    [InlineData("tar", 0)]
    [InlineData("tar.gz", 0)]
    [InlineData("tar.zst", 0)]
    [InlineData("tar.zst", 1500)]
    [InlineData("tar", 30_000)]
    [InlineData("zip", 30_000)]
    public void EveryStoredMemberKeepsItsOwnBytesAfterTheReaderIsGone(string format, int smallFiles) {
        var random = new Random(7);
        var files = Sizes.Concat(Enumerable.Range(0, smallFiles).Select(index => index * 37 % 4801)).Select((size, index) => {
            var data = new byte[size];
            random.NextBytes(data);
            return (Path: $"folder{index % 5}/{index}.bin", Data: data);
        }).ToArray();

        IReadOnlyList<ArchiveEntryData> read;
        using (ArchiveReader reader = ArchiveReader.Open(new MemoryStream(Write(format, files)))) read = reader.ReadFiles();

        Assert.Equal(files.Select(file => file.Path), read.Select(file => file.Entry.Path));
        Assert.All(files.Zip(read, (source, member) => (source, member)), pair => Assert.True(pair.member.Bytes.Span.SequenceEqual(pair.source.Data)));
    }

    [Fact]
    public void ADamagedStoredMemberFailsTheWholeReadAsItDoesAlone() {
        byte[] marker = System.Text.Encoding.ASCII.GetBytes("the second file");
        byte[] archive = Write("zip", new[] { ("a", new byte[2000]), ("b", marker), ("c", new byte[3000]) });
        archive[archive.AsSpan().IndexOf(marker)] ^= 1;
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(archive));

        var alone = Assert.Throws<OfficeInvalidFileException>(() => reader.OpenRead(1));
        var together = Assert.Throws<OfficeInvalidFileException>(() => reader.ReadFiles());

        Assert.Equal((alone.Message, alone.Offset), (together.Message, together.Offset));
    }

    [Theory]
    [InlineData("zip")]
    [InlineData("tar")]
    public void ASmallSelectionDoesNotKeepTheWholeArchiveAlive(string format) {
        byte[] archive = Write(format, new[] { ("large", new byte[500_000]), ("small", new byte[100]) });
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(archive));

        ArchiveEntryData small = Assert.Single(reader.ReadFiles(entry => entry.Path == "small"));

        Assert.True(MemoryMarshal.TryGetArray(small.Bytes, out ArraySegment<byte> held));
        Assert.Equal(100, held.Array!.Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MembersOfAStagedArchiveKeepAboutTheirOwnSizeInMemoryInAnyOrder(bool reversed) {
        // 12 MiB, so staging is a temporary file.
        const int count = 3000, size = 4096;
        byte[] archive = Write("tar.gz", Enumerable.Range(0, count).Select(index => (index + ".bin", Enumerable.Repeat((byte)index, size).ToArray())));
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(archive));
        IEnumerable<int> ordinals = Enumerable.Range(0, count);

        using ArchiveReadBatch batch = reader.ReadMembers((reversed ? ordinals.Reverse() : ordinals).ToArray(), (long)count * size);

        var held = new HashSet<byte[]>();
        foreach (ArchiveReadMember member in batch.Members) {
            ReadOnlyMemory<byte> bytes = ((ArchiveMemberContent)member.Content).Bytes;
            Assert.True(MemoryMarshal.TryGetArray(bytes, out ArraySegment<byte> array));
            held.Add(array.Array!);
            Assert.Equal(size, bytes.Length);
            Assert.True(bytes.Span.SequenceEqual(Enumerable.Repeat((byte)member.Entry.Ordinal, size).ToArray()));
        }
        Assert.InRange(held.Sum(array => (long)array.Length), 1, 2L * count * size);
    }

    [Fact]
    public void AChecksumIsTheSameForEveryLengthAndStart() {
        var data = new byte[1200];
        new Random(3).NextBytes(data);
        for (int start = 0; start < 3; start++) {
            uint expected = uint.MaxValue;
            for (int length = 0; length < data.Length - start; length++) {
                Assert.Equal(~expected, OfficeCrc32.Compute(data, start, length));
                expected ^= data[start + length];
                for (int bit = 0; bit < 8; bit++) expected = (expected >> 1) ^ (0xEDB88320u & (uint)-(int)(expected & 1));
            }
        }
    }

    private static byte[] Write(string format, IEnumerable<(string Path, byte[] Data)> files) {
        using var output = new MemoryStream();
        ArchiveWriterOptions options = format == "zip" ? new ZipArchiveWriterOptions { Compression = ArchiveCompression.Stored } : new ArchiveWriterOptions();
        options.LeaveOpen = true;
        ArchiveFormat type = format switch {
            "zip" => ArchiveFormat.Zip,
            "tar" => ArchiveFormat.Tar,
            "tar.gz" => ArchiveFormat.TarGZip,
            _ => ArchiveFormat.TarZstandard
        };
        using (ArchiveWriter writer = ArchiveWriter.Create(output, type, options)) {
            foreach ((string path, byte[] data) in files) writer.Add(ArchiveWriteEntry.File(path, data));
            writer.Complete();
        }
        return output.ToArray();
    }
}
