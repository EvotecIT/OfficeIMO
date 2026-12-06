using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class CabArchiveWriterTests {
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
        CabArchiveWriter.Create(destination, members);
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

        using var inspection = ArchiveInspector.Open(new MemoryStream(cabinet));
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
        CabArchiveWriter.CreateFromDirectory(source, path);
        byte[] original = File.ReadAllBytes(path);
        Assert.Throws<IOException>(() => CabArchiveWriter.CreateFromDirectory(source, path));
        Assert.Equal(original, File.ReadAllBytes(path));

        string extracted = Path.Combine(fixture.Destination, "extracted");
        var result = ArchiveExtractor.Extract(path, extracted);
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
        Assert.Same(failure, Assert.Throws<IOException>(() => CabArchiveWriter.Create(destination, new[] { first, broken })));
        Assert.Equal(new byte[] { 42 }, destination.ToArray());

        Directory.CreateDirectory(fixture.Destination);
        string cancelledPath = Path.Combine(fixture.Destination, "cancelled.cab");
        ArchiveWriteEntry cancel = ArchiveWriteEntry.File("second", () => {
            token.Cancel();
            return new MemoryStream(new byte[100]);
        });
        Assert.Throws<OperationCanceledException>(() => CabArchiveWriter.Create(cancelledPath, new[] { first, cancel },
            cancellationToken: token.Token));
        Assert.Empty(Directory.EnumerateFileSystemEntries(fixture.Destination));
    }

    [Fact]
    public void RejectsUnsafeAndUnrepresentableNamesBeforeOpeningMembers() {
        var unopened = ArchiveWriteEntry.File("content.txt", () => throw new InvalidOperationException("Unexpected source read."));
        Assert.Throws<ArchiveCorruptionException>(() => Write(new[] { unopened, ArchiveWriteEntry.File("CONTENT.TXT", Array.Empty<byte>()) }));
        Assert.Throws<ArchiveCorruptionException>(() => Write(new[] { unopened, ArchiveWriteEntry.File("../elsewhere", Array.Empty<byte>()) }));
        Assert.Throws<InvalidDataException>(() => Write(new[] {
            unopened, ArchiveWriteEntry.File("a/" + new string('é', 127), Array.Empty<byte>())
        }));
        Assert.Throws<NotSupportedException>(() => Write(new[] { unopened, ArchiveWriteEntry.Directory("explicit") }));
        Assert.Throws<ArgumentException>(() => Write(Array.Empty<ArchiveWriteEntry>()));
    }

    [Fact]
    public void EmptyFilesCanMakeUpTheEntireCabinet() {
        byte[] content = Write(new[] { ArchiveWriteEntry.File("empty", Array.Empty<byte>()) });
        using var inspection = ArchiveInspector.Open(new MemoryStream(content));
        Assert.Equal(0, Assert.Single(inspection.Entries).FolderFrameCount);
        using var member = inspection.OpenRead(0);
        Assert.Equal(-1, member.ReadByte());
    }

    [Fact]
    public void WritesTheMaximumInteroperableUtf8Name() {
        string name = "a/" + new string('é', 126) + "x";
        Assert.Equal(255, Encoding.UTF8.GetByteCount(name));
        byte[] content = Write(ArchiveWriteEntry.File(name, new byte[] { 17 }));
        using var inspection = ArchiveInspector.Open(new MemoryStream(content));
        Assert.Equal(name.Replace('/', '\\'), Assert.Single(inspection.Entries).RawName);
    }

    private static byte[] Write(params ArchiveWriteEntry[] members) {
        using var stream = new MemoryStream();
        CabArchiveWriter.Create(stream, members);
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
