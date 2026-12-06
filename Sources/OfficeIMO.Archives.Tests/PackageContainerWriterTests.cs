namespace OfficeIMO.Archives.Tests;

public sealed class PackageContainerWriterTests {
    internal const string ArLongName = "portable BSD inline name.txt";
    internal const string CpioName = "pkg/data.txt";
    internal const string Payload = "independent readback\n";

    internal static ArchiveWriteEntry[] ArEntries() => new[] {
        ArchiveWriteEntry.File("empty", Array.Empty<byte>()),
        ArchiveWriteEntry.File(ArLongName, () => new NonSeekablePayload(Encoding.ASCII.GetBytes(Payload)))
    };

    internal static ArchiveWriteEntry[] CpioEntries() => new[] {
        ArchiveWriteEntry.Directory("pkg"),
        ArchiveWriteEntry.File(CpioName, () => new NonSeekablePayload(Encoding.ASCII.GetBytes(Payload)), unixExecuteBits: 0x40)
    };

    [Fact]
    public void ArWriterProducesThePinnedPortableBsdArtifact() {
        using var result = new MemoryStream();
        ArArchiveWriter.Create(result, ArEntries());
        Assert.Equal("e5e23a75f30253d11fa02e0334e50cc72ac85bbfa3ab1d9a67b29236c2b9e2ac", Hash(result.ToArray()));
    }

    [Fact]
    public void ArWriterDisambiguatesTheBsdInlineNameMarker() {
        using var output = new MemoryStream();
        byte[] bytes = Encoding.ASCII.GetBytes(Payload);
        ArArchiveWriter.Create(output, new[] { ArchiveWriteEntry.File("#1", bytes) });
        using var archive = ArchiveInspector.Open(output);
        Assert.Equal("#1", Assert.Single(archive.Entries).RawName);
        using var content = new StreamReader(archive.OpenRead(0));
        Assert.Equal(Payload, content.ReadToEnd());
    }

    [Fact]
    public void ArWriterRejectsAnUnsupportedTimestampBeforeWriting() {
        using var output = new MemoryStream();
        var date = new DateTimeOffset(1969, 12, 31, 0, 0, 0, TimeSpan.Zero);
        Assert.Throws<InvalidDataException>(() =>
            ArArchiveWriter.Create(output, new[] { ArchiveWriteEntry.File("member", Array.Empty<byte>(), date) }));
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData(CpioArchiveFormat.Newc, "e07e7d4bff1cbc2deba51301bfd8909339192583bf93edb399040c69dd132adc")]
    [InlineData(CpioArchiveFormat.Crc, "a56e802b3fd6ae1c860d4d3efa3223a1fefa76a1a357c04d04b4fbcfb77f50d7")]
    [InlineData(CpioArchiveFormat.Odc, "644c5d8fa93724e0b55fa027ede7ae18737f93c2d500a47fffb8ecbb838f22d2")]
    public void CpioWriterProducesThePinnedArtifactForItsSelectedProfile(CpioArchiveFormat format, string expected) {
        using var result = new MemoryStream();
        CpioArchiveWriter.Create(result, CpioEntries(), new() { Format = format });
        Assert.Equal(expected, Hash(result.ToArray()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WriterValidationFailureKeepsTheCallerStreamAndFileUnpublished(bool ar) {
        using var scratch = new ArchiveFixtures();
        string path = Path.Combine(scratch.Root, "out");
        var entries = new[] {
            ArchiveWriteEntry.File("complete.txt", Encoding.ASCII.GetBytes(Payload)),
            ArchiveWriteEntry.File("../unsafe.txt", Array.Empty<byte>())
        };
        using var result = new MemoryStream();
        result.WriteByte(42);
        if (ar) {
            Assert.Throws<ArchiveCorruptionException>(() => ArArchiveWriter.Create(result, entries));
            Assert.Throws<ArchiveCorruptionException>(() => ArArchiveWriter.Create(path, entries));
        } else {
            Assert.Throws<ArchiveCorruptionException>(() => CpioArchiveWriter.Create(result, entries));
            Assert.Throws<ArchiveCorruptionException>(() => CpioArchiveWriter.Create(path, entries));
        }
        Assert.Equal(new byte[] { 42 }, result.ToArray());
        Assert.Empty(Directory.EnumerateFileSystemEntries(scratch.Root));
    }

    private static string Hash(byte[] bytes) {
        using var digest = System.Security.Cryptography.SHA256.Create();
        return BitConverter.ToString(digest.ComputeHash(bytes)).Replace("-", string.Empty).ToLowerInvariant();
    }

    private sealed class NonSeekablePayload : MemoryStream {
        internal NonSeekablePayload(byte[] bytes) : base(bytes, writable: false) { }
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    }
}
