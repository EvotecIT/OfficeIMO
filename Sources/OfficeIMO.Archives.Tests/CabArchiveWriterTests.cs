using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class CabArchiveWriterTests {
    [Fact]
    public void LzxPreservesTreesAcrossStoredFramesAndMemberBoundaries() {
        byte[] first = Enumerable.Repeat((byte)0xe8, 32000).ToArray();
        byte[] second = new byte[65536 + 769];
        new Random(42).NextBytes(second);
        Array.Clear(second, 33536, 32768);
        using var output = new MemoryStream();
        using (var writer = ArchiveWriter.Create(output, ArchiveFormat.Cab,
            new ArchiveWriterOptions { CabCompression = ArchiveCompression.Lzx, LeaveOpen = true })) {
            writer.Add(ArchiveWriteEntry.File("first", first));
            writer.Add(ArchiveWriteEntry.File("second", second));
            writer.Complete();
        }

        byte[] cabinet = output.ToArray();
        using var sha256 = SHA256.Create();
        Assert.Equal("b76a0841a0691bf7f69d48f7a54b20dbc17151a20cc69897be25f86f9dbe904d",
            BitConverter.ToString(sha256.ComputeHash(cabinet)).Replace("-", "").ToLowerInvariant());
        Assert.Equal(0x0f03, Read16(cabinet, 42));
        Assert.True(cabinet.Length < first.Length + second.Length - 32768);
        output.Position = 0;
        using var archive = ArchiveReader.Open(output);
        using var a = archive.OpenRead(0);
        Assert.Equal(first, Read(a));
        using var b = archive.OpenRead(1);
        Assert.Equal(second, Read(b));
    }

    [Fact]
    public void WritesOneMsZipFolderAcrossFileBoundariesAndNonseekableStreams() {
        byte[] first = Enumerable.Repeat((byte)'a', 32_000).ToArray();
        byte[] second = ArchiveDeflateEncoderTests.Sample("random").Take(97_111).ToArray();
        var date = new DateTimeOffset(2024, 5, 6, 7, 8, 9, TimeSpan.FromHours(2));
        ArchiveWriteEntry[] members = {
            ArchiveWriteEntry.File("dir/żółć.txt", first, date),
            ArchiveWriteEntry.File("data.bin", () => new ZipArchiveWriterTests.NonSeekableStream(second)),
            ArchiveWriteEntry.File("empty", Array.Empty<byte>())
        };
        using var destination = new ZipArchiveWriterTests.NonSeekableWriteStream();
        TestArchives.Write(ArchiveFormat.Cab, destination, members);
        byte[] cabinet = destination.ToArray();
        Assert.True(destination.CanWrite);
        Assert.Equal(cabinet, Write(members));
        using var sha256 = SHA256.Create();
        Assert.Equal("6dd384cfad535307ddc61d184355a467595e0f646f6e9bb7a2926b3695eef434",
            BitConverter.ToString(sha256.ComputeHash(cabinet)).Replace("-", "").ToLowerInvariant());

        int folderOffset = (int)Read32(cabinet, 36);
        Assert.Equal(cabinet.Length, (int)Read32(cabinet, 8));
        Assert.Equal(4, Read16(cabinet, 40));
        Assert.Equal(1, Read16(cabinet, 42));
        Assert.True(Read16(cabinet, folderOffset + 4) < 2_000);
        int nextFrame = folderOffset + 8 + Read16(cabinet, folderOffset + 4);
        Assert.Equal(32_775, Read16(cabinet, nextFrame + 4));
        Assert.Equal(1, cabinet[nextFrame + 10] & 7);
        Assert.Equal(0x58A6, Read16(cabinet, 54));
        Assert.Equal(0x2904, Read16(cabinet, 56));
        Assert.Equal(0xA0, Read16(cabinet, 58));

        using var inspection = ArchiveReader.Open(new MemoryStream(cabinet));
        Assert.Equal(ArchiveFormat.Cab, inspection.Format);
        Assert.Equal(new[] { "dir\\żółć.txt", "data.bin", "empty" }, inspection.Entries.Select(entry => entry.RawName));
        Assert.All(inspection.Entries, entry => {
            Assert.Equal(4, entry.FolderFrameCount);
            Assert.Equal(4, entry.FolderChecksumFrameCount);
        });
        using var batch = inspection.ReadMembers(new[] { 1, 0, 2 }, maxSelectedBytes: first.Length + second.Length);
        Assert.Equal(second, Read(batch.Members[0].Content));
        Assert.Equal(first, Read(batch.Members[1].Content));
        Assert.Empty(Read(batch.Members[2].Content));
    }

    [Fact]
    public void DirectoryCreationKeepsFilesAndEmptyMembers() {
        using var fixture = new ArchiveFixtures();
        string source = Path.Combine(fixture.Destination, "source");
        Directory.CreateDirectory(Path.Combine(source, "empty-dir"));
        Directory.CreateDirectory(Path.Combine(source, "docs"));
        File.WriteAllText(Path.Combine(source, "docs", "readme.txt"), "CAB content");
        File.WriteAllBytes(Path.Combine(source, "empty.txt"), Array.Empty<byte>());
        string path = Path.Combine(fixture.Destination, "created.cab");
        TestArchives.Write(ArchiveFormat.Cab, path, ArchiveWriteEntry.FromDirectory(source).Where(entry => !entry.IsDirectory));
        byte[] original = File.ReadAllBytes(path);
        Assert.Throws<NotSupportedException>(() => TestArchives.Write(ArchiveFormat.Cab, path, ArchiveWriteEntry.FromDirectory(source)));
        Assert.Equal(original, File.ReadAllBytes(path));

        string extracted = Path.Combine(fixture.Destination, "extracted");
        var result = ArchiveReader.Extract(path, extracted);
        Assert.Equal(ArchiveFormat.Cab, result.Format);
        Assert.Equal("CAB content", File.ReadAllText(Path.Combine(extracted, "docs", "readme.txt")));
        Assert.Empty(File.ReadAllBytes(Path.Combine(extracted, "empty.txt")));
        Assert.False(Directory.Exists(Path.Combine(extracted, "empty-dir")));
    }

    [Fact]
    public void ASourceFailureOrCancellationNeverPublishesAPartialCabinet() {
        using var fixture = new ArchiveFixtures();
        using var token = new CancellationTokenSource();
        using var destination = new MemoryStream();
        destination.WriteByte(42);
        ArchiveWriteEntry first = ArchiveWriteEntry.File("first", new byte[64_000]);
        var failure = new IOException("Source interrupted.");
        ArchiveWriteEntry broken = ArchiveWriteEntry.File("broken", () => throw failure);
        Assert.Same(failure, Assert.Throws<IOException>(() => TestArchives.Write(ArchiveFormat.Cab, destination, new[] { first, broken })));
        Assert.Equal(new byte[] { 42 }, destination.ToArray());

        Directory.CreateDirectory(fixture.Destination);
        string cancelledPath = Path.Combine(fixture.Destination, "cancelled.cab");
        ArchiveWriteEntry cancel = ArchiveWriteEntry.File("second", () => {
            token.Cancel();
            return new MemoryStream(new byte[100]);
        });
        Assert.Throws<OperationCanceledException>(() => TestArchives.Write(ArchiveFormat.Cab, cancelledPath, new[] { first, cancel },
            cancellationToken: token.Token));
        Assert.Empty(Directory.EnumerateFileSystemEntries(fixture.Destination));
    }

    [Fact]
    public void RejectsUnsafeAndUnrepresentableNamesBeforeOpeningTheMember() {
        static ArchiveWriteEntry Unopened(string path) =>
            ArchiveWriteEntry.File(path, () => throw new InvalidOperationException("Unexpected source read."));
        var first = ArchiveWriteEntry.File("content.txt", Array.Empty<byte>());
        Assert.Throws<InvalidDataException>(() => Write(new[] { first, Unopened("CONTENT.TXT") }));
        Assert.Throws<InvalidDataException>(() => Write(new[] { first, Unopened("../elsewhere") }));
        Assert.Throws<InvalidDataException>(() => Write(new[] { first, Unopened("a/" + new string('é', 127)) }));
        Assert.Throws<NotSupportedException>(() => Write(new[] { first, ArchiveWriteEntry.Directory("explicit") }));
        Assert.Throws<ArgumentException>(() => Write(Array.Empty<ArchiveWriteEntry>()));
    }

    [Fact]
    public void EmptyFilesCanMakeUpTheEntireCabinet() {
        byte[] content = Write(new[] { ArchiveWriteEntry.File("empty", Array.Empty<byte>()) });
        using var inspection = ArchiveReader.Open(new MemoryStream(content));
        Assert.Equal(0, Assert.Single(inspection.Entries).FolderFrameCount);
        using var member = inspection.OpenRead(0);
        Assert.Equal(-1, member.ReadByte());
    }

    [Fact]
    public void WritesTheMaximumInteroperableUtf8Name() {
        string name = "a/" + new string('é', 126) + "x";
        Assert.Equal(255, Encoding.UTF8.GetByteCount(name));
        byte[] content = Write(ArchiveWriteEntry.File(name, new byte[] { 17 }));
        using var inspection = ArchiveReader.Open(new MemoryStream(content));
        Assert.Equal(name.Replace('/', '\\'), Assert.Single(inspection.Entries).RawName);
    }

    private static byte[] Write(params ArchiveWriteEntry[] members) {
        using var stream = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Cab, stream, members);
        return stream.ToArray();
    }

    private static int Read16(byte[] data, int offset) => data[offset] | data[offset + 1] << 8;

    private static uint Read32(byte[] data, int offset) =>
        (uint)(Read16(data, offset) | Read16(data, offset + 2) << 16);

    private static byte[] Read(Stream stream) {
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }
}
