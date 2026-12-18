namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveStreamingAdmissionTests {
    [Fact]
    public void ForwardTarChargesItsInputOnceAndSelectsOnlyOpenedMembers() {
        byte[] tar = Tar(("a.txt", new byte[100]), ("b.txt", new byte[200]));
        var budget = new ArchiveOperationBudget();
        var source = new CountingStream(tar);

        foreach (ArchiveStreamEntry entry in ArchiveReader.Enumerate(source, new ArchiveReaderOptions { OperationBudget = budget })) {
            if (entry.Entry.Path != "b.txt") continue;
            using Stream content = entry.OpenRead();
            content.CopyTo(Stream.Null);
        }

        Assert.Equal(source.BytesRead, budget.Usage.InputBytes);
        Assert.Equal(200, budget.Usage.SelectedBytes);
    }

    [Fact]
    public void ForwardTarRefusesAPayloadAboveTheSharedSelection() {
        byte[] tar = Tar(("large.bin", new byte[4096]));
        var budget = new ArchiveOperationBudget(new() { MaxSelectedBytes = 1024 });

        ArchiveStreamEntry entry = ArchiveReader.Enumerate(new ZipArchiveWriterTests.NonSeekableStream(tar),
            new ArchiveReaderOptions { OperationBudget = budget }).First();

        var error = Assert.Throws<OfficeLimitExceededException>(() => entry.OpenRead());
        Assert.Equal("Operation.MaxSelectedBytes", error.LimitName);
    }

    [Fact]
    public void ForwardTarListsOversizedMembersWhenTheSizeLimitIsDeferred() {
        byte[] tar = Tar(("two.bin", new byte[2]));
        var options = new ArchiveReaderOptions { MaxEntryBytes = 1, DeferTarEntrySizeLimitUntilRead = true };

        ArchiveStreamEntry entry = ArchiveReader.Enumerate(new ZipArchiveWriterTests.NonSeekableStream(tar), options).First();

        Assert.Equal(2, entry.Entry.Length);
        Assert.Throws<OfficeLimitExceededException>(() => entry.OpenRead());
    }

    [Fact]
    public void ATarWhoseFirstNameLooksLikeCodecMagicStillStreams() {
        byte[] tar = Tar(("LZIP-notes.txt", Encoding.ASCII.GetBytes("first")), ("rest.bin", new byte[256 * 1024]));
        var source = new CountingStream(tar);

        ArchiveStreamEntry first = ArchiveReader.Enumerate(source).First();
        using (var reader = new StreamReader(first.OpenRead())) Assert.Equal("first", reader.ReadToEnd());

        Assert.True(source.BytesRead < tar.Length / 2, "The first member is available before the rest of the stream is read.");
    }

    [Fact]
    public void AutomaticGZipDetectionAdmitsNonseekableInputOnce() {
        byte[] plain = Encoding.ASCII.GetBytes(string.Concat(Enumerable.Repeat("gzip once ", 200)));
        using var packed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(plain), packed, ArchiveCompression.GZip);
        byte[] compressed = packed.ToArray();
        var budget = new ArchiveOperationBudget(new() { MaxInputBytes = compressed.Length });

        using var output = new MemoryStream();
        ArchiveCodec.Decompress(new ZipArchiveWriterTests.NonSeekableStream(compressed), output,
            new ArchiveDecompressionOptions { OperationBudget = budget });

        Assert.Equal(plain, output.ToArray());
        Assert.Equal(compressed.Length, budget.Usage.InputBytes);
    }

    [Fact]
    public async Task AsynchronousStagingStopsAtTheSharedInputAllowance() {
        byte[] zip = ArchiveZipInspectionTests.Zip(("a.txt", new string('x', 64 * 1024)));
        var budget = new ArchiveOperationBudget(new() { MaxInputBytes = 1024 });

        var error = await Assert.ThrowsAsync<OfficeLimitExceededException>(() => ArchiveReader.OpenAsync(
            new ZipArchiveWriterTests.NonSeekableStream(zip), new ArchiveReaderOptions { OperationBudget = budget }));

        Assert.Equal("Operation.MaxInputBytes", error.LimitName);
        Assert.True(budget.Usage.InputBytes <= 1024);
    }

    [Fact]
    public async Task AsynchronousOpenOfANonseekableStreamChargesItsInputOnce() {
        byte[] zip = ArchiveZipInspectionTests.Zip(("a.txt", "abc"));
        var budget = new ArchiveOperationBudget();

        using ArchiveReader reader = await ArchiveReader.OpenAsync(new ZipArchiveWriterTests.NonSeekableStream(zip),
            new ArchiveReaderOptions { OperationBudget = budget });

        Assert.Equal(zip.Length, budget.Usage.InputBytes);
    }

    [Fact]
    public void ReservedTarMembersReadThroughTemporaryStorageAreChargedOnce() {
        const int length = 9 * 1024 * 1024;
        byte[] tar = Tar(("report.txt", new byte[length]));
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(tar), new ArchiveReaderOptions { MaxExpandedBytes = length });

        reader.ReserveTarSelection(reader.Entries, CancellationToken.None);
        using Stream content = reader.OpenRead(0);

        Assert.Equal(length, content.Length);
    }

    [Fact]
    public void ASeekableStreamIsExtractedFromItsBeginningAndKeepsItsPosition() {
        using var fixture = new ArchiveFixtures();
        var source = new MemoryStream(Tar(("a.txt", Encoding.ASCII.GetBytes("abc"))));
        source.Position = source.Length;

        ArchiveExtractionResult result = ArchiveReader.Extract(new[] { (Stream)source }, fixture.Destination);

        Assert.Equal("a.txt", Assert.Single(result.Files).RelativePath);
        Assert.Equal(source.Length, source.Position);
    }

    [Fact]
    public void ASingleOrderedVolumeIsDetectedFromItsSignatureBeforeItsName() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "backup.br");
        File.WriteAllBytes(path, ArchiveZipInspectionTests.Zip(("a.txt", "abc")));

        using ArchiveReader reader = ArchiveReader.Open(new[] { path });
        ArchiveExtractionResult result = ArchiveReader.Extract(new[] { path }, fixture.Destination);

        Assert.Equal(ArchiveFormat.Zip, reader.Format);
        Assert.Equal("a.txt", Assert.Single(result.Files).RelativePath);
    }

    private static byte[] Tar(params (string Name, byte[] Content)[] files) {
        using var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.Tar, new ArchiveWriterOptions { LeaveOpen = true })) {
            foreach (var (name, content) in files) writer.Add(ArchiveWriteEntry.File(name, content));
            writer.Complete();
        }
        return output.ToArray();
    }

    private sealed class CountingStream(byte[] bytes) : Stream {
        private readonly MemoryStream _inner = new(bytes, writable: false);
        public long BytesRead { get; private set; }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = _inner.Read(buffer, offset, Math.Min(count, 4096));
            BytesRead += read;
            return read;
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
