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
        ArchiveWriteEntry.File(CpioName, () => new NonSeekablePayload(Encoding.ASCII.GetBytes(Payload)), unixMode: 0x1E4)
    };

    [Fact]
    public void ArWriterProducesThePinnedPortableBsdArtifact() {
        using var result = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Ar, result, ArEntries());
        Assert.Equal("e5e23a75f30253d11fa02e0334e50cc72ac85bbfa3ab1d9a67b29236c2b9e2ac", Hash(result.ToArray()));
    }

    [Fact]
    public void ArWriterDisambiguatesTheBsdInlineNameMarker() {
        using var output = new MemoryStream();
        byte[] bytes = Encoding.ASCII.GetBytes(Payload);
        TestArchives.Write(ArchiveFormat.Ar, output, new[] { ArchiveWriteEntry.File("#1", bytes) });
        using var archive = ArchiveReader.Open(output);
        Assert.Equal("#1", Assert.Single(archive.Entries).RawName);
        using var content = new StreamReader(archive.OpenRead(0));
        Assert.Equal(Payload, content.ReadToEnd());
    }

    [Fact]
    public void ArWriterRejectsAnUnsupportedTimestampBeforeWriting() {
        using var output = new MemoryStream();
        var date = new DateTimeOffset(1969, 12, 31, 0, 0, 0, TimeSpan.Zero);
        Assert.Throws<InvalidDataException>(() =>
            TestArchives.Write(ArchiveFormat.Ar, output, new[] { ArchiveWriteEntry.File("member", Array.Empty<byte>(), date) }));
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData(CpioArchiveFormat.Newc, "e07e7d4bff1cbc2deba51301bfd8909339192583bf93edb399040c69dd132adc")]
    [InlineData(CpioArchiveFormat.Crc, "a56e802b3fd6ae1c860d4d3efa3223a1fefa76a1a357c04d04b4fbcfb77f50d7")]
    [InlineData(CpioArchiveFormat.Odc, "644c5d8fa93724e0b55fa027ede7ae18737f93c2d500a47fffb8ecbb838f22d2")]
    public void CpioWriterProducesThePinnedArtifactForItsSelectedProfile(CpioArchiveFormat format, string expected) {
        using var result = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Cpio, result, CpioEntries(), new CpioArchiveWriterOptions { Format = format });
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
            Assert.Throws<InvalidDataException>(() => TestArchives.Write(ArchiveFormat.Ar, result, entries));
            Assert.Throws<InvalidDataException>(() => TestArchives.Write(ArchiveFormat.Ar, path, entries));
        } else {
            Assert.Throws<InvalidDataException>(() => TestArchives.Write(ArchiveFormat.Cpio, result, entries));
            Assert.Throws<InvalidDataException>(() => TestArchives.Write(ArchiveFormat.Cpio, path, entries));
        }
        Assert.Equal(new byte[] { 42 }, result.ToArray());
        Assert.Empty(Directory.EnumerateFileSystemEntries(scratch.Root));
    }

    [Theory]
    [InlineData("cab")]
    [InlineData("ar")]
    [InlineData("cpio")]
    [InlineData("7z")]
    public void BufferedWritersCopyEntryContentWhenItIsAdded(string kind) {
        using var scratch = new ArchiveFixtures();
        string sourcePath = Path.Combine(scratch.Root, "source.txt");
        File.WriteAllText(sourcePath, Payload);
        byte[] bytes = Encoding.ASCII.GetBytes(Payload);
        using var destination = new MemoryStream();
        using (ArchiveWriter writer = CreateBufferedWriter(kind, destination)) {
            writer.Add(ArchiveWriteEntry.File("file.txt", () => File.OpenRead(sourcePath)));
            writer.Add(ArchiveWriteEntry.File("array.txt", bytes));
            File.Delete(sourcePath);
            Array.Clear(bytes, 0, bytes.Length);
        }

        destination.Position = 0;
        using ArchiveReader inspection = ArchiveReader.Open(destination);
        Assert.All(inspection.ReadFiles(), file => Assert.Equal(Payload, Encoding.ASCII.GetString(file.Bytes.ToArray())));
        Assert.Equal(2, inspection.ReadFiles().Count);
    }

    [Theory]
    [InlineData("cab", true)]
    [InlineData("ar", true)]
    [InlineData("cpio", true)]
    [InlineData("7z", true)]
    [InlineData("cab", false)]
    [InlineData("ar", false)]
    [InlineData("cpio", false)]
    [InlineData("7z", false)]
    public void BufferedWritersPublishNothingAfterAFailedOrCancelledEntry(string kind, bool cancelled) {
        using var destination = new MemoryStream();
        using (ArchiveWriter writer = CreateBufferedWriter(kind, destination)) {
            writer.Add(ArchiveWriteEntry.File("first.txt", Encoding.ASCII.GetBytes(Payload)));
            if (cancelled) {
                using var cancellation = new CancellationTokenSource();
                cancellation.Cancel();
                Assert.ThrowsAny<OperationCanceledException>(() =>
                    writer.Add(ArchiveWriteEntry.File("second.txt", Encoding.ASCII.GetBytes(Payload)), cancellation.Token));
            } else {
                Assert.Throws<IOException>(() => writer.Add(ArchiveWriteEntry.File("second.txt", () => new FailingAfterOneBlock())));
            }
            Assert.Throws<InvalidOperationException>(() => writer.Complete());
        }
        Assert.Equal(0, destination.Length);
    }

    [Fact]
    public void CancellingWhileTheArchiveIsWrittenStopsIt() {
        using var destination = new MemoryStream();
        using var cancellation = new CancellationTokenSource();
        var options = new SevenZipArchiveWriterOptions { Password = "secret", InitializationVectorSource = _ => cancellation.Cancel() };
        using (var writer = new SevenZipArchiveWriter(destination, options, leaveOpen: true)) {
            writer.Add(ArchiveWriteEntry.File("file.bin", new byte[1 << 20]));
            Assert.ThrowsAny<OperationCanceledException>(() => writer.Complete(cancellation.Token));
        }
        Assert.Equal(0, destination.Length);
    }

    private static ArchiveWriter CreateBufferedWriter(string kind, Stream destination) => kind switch {
        "cab" => new CabArchiveWriter(destination, leaveOpen: true),
        "ar" => new ArArchiveWriter(destination, leaveOpen: true),
        "cpio" => new CpioArchiveWriter(destination, leaveOpen: true),
        _ => new SevenZipArchiveWriter(destination, leaveOpen: true)
    };

    private sealed class FailingAfterOneBlock : MemoryStream {
        private bool _read;
        public override int Read(byte[] buffer, int offset, int count) {
            if (_read) throw new IOException("The source failed.");
            _read = true;
            buffer[offset] = 42;
            return 1;
        }
    }

    private static string Hash(byte[] bytes) {
        using var digest = System.Security.Cryptography.SHA256.Create();
        return BitConverter.ToString(digest.ComputeHash(bytes)).Replace("-", string.Empty).ToLowerInvariant();
    }

    internal sealed class NonSeekablePayload : MemoryStream {
        internal NonSeekablePayload(byte[] bytes) : base(bytes, writable: false) { }
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    }
}
