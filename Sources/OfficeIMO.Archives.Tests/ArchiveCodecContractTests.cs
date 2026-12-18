namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveCodecContractTests {
    private static readonly byte[] Content = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("Single stream codec content. ", 2000)));

    public static TheoryData<ArchiveCompression> Methods() => new() {
        ArchiveCompression.GZip, ArchiveCompression.BZip2, ArchiveCompression.Xz, ArchiveCompression.Lzip,
        ArchiveCompression.Lz4, ArchiveCompression.Zstandard, ArchiveCompression.Brotli
    };

    [Theory]
    [MemberData(nameof(Methods))]
    public async Task CompressedStreamsRoundTripAndDetectTheirMethod(ArchiveCompression method) {
        using var packed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(Content), packed, method);

        using var asyncPacked = new MemoryStream();
        await ArchiveCodec.CompressAsync(new MemoryStream(Content), asyncPacked, method);
        Assert.Equal(packed.ToArray(), asyncPacked.ToArray());

        using var viaStream = new MemoryStream();
        using (Stream writer = ArchiveCodec.CreateCompressionStream(viaStream, method, new ArchiveCompressionOptions { LeaveOpen = true })) writer.Write(Content, 0, Content.Length);
        Assert.Equal(packed.ToArray(), viaStream.ToArray());

        var options = new ArchiveDecompressionOptions { Method = method == ArchiveCompression.Brotli ? method : null };
        using var plain = new MemoryStream();
        packed.Position = 0;
        ArchiveDecompressionResult result = ArchiveCodec.Decompress(packed, plain, options);
        Assert.Equal(method, result.Method);
        Assert.Equal(Content.LongLength, result.Length);
        Assert.Equal(Content, plain.ToArray());

        using var asyncPlain = new MemoryStream();
        packed.Position = 0;
        ArchiveDecompressionResult asyncResult = await ArchiveCodec.DecompressAsync(new NonSeekableStream(packed), asyncPlain, options);
        Assert.Equal(method, asyncResult.Method);
        Assert.Equal(Content, asyncPlain.ToArray());
    }

    [Fact]
    public void BrotliWithoutANamedMethodAndContainerMethodsAreRefused() {
        using var packed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(Content), packed, ArchiveCompression.Brotli);
        packed.Position = 0;
        Assert.Throws<NotSupportedException>(() => ArchiveCodec.Decompress(packed, Stream.Null));
        Assert.Throws<NotSupportedException>(() => ArchiveCodec.Compress(new MemoryStream(Content), Stream.Null, ArchiveCompression.Lzma2));
        Assert.Throws<NotSupportedException>(() =>
            ArchiveCodec.Decompress(new MemoryStream(Content), Stream.Null, new ArchiveDecompressionOptions { Method = ArchiveCompression.Lzma2 }));
    }

    [Fact]
    public void ProgressReportsTheFinalByteCount() {
        var reports = new List<ArchiveProgress>();
        using var packed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(Content), packed, ArchiveCompression.GZip,
            new ArchiveCompressionOptions { Progress = new SynchronousProgress<ArchiveProgress>(reports.Add) });
        Assert.Equal(Content.LongLength, reports[reports.Count - 1].BytesProcessed);
        Assert.Equal(Content.LongLength, reports[reports.Count - 1].TotalBytes);
    }

    [Fact]
    public void GZipHeaderFieldsRoundTrip() {
        var time = new DateTimeOffset(2024, 1, 2, 3, 4, 5, TimeSpan.Zero);
        using var packed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(Content), packed, ArchiveCompression.GZip,
            new ArchiveCompressionOptions { FileName = "notes.txt", ModificationTime = time });
        packed.Position = 0;
        ArchiveDecompressionResult result = ArchiveCodec.Decompress(packed, Stream.Null);
        Assert.Equal("notes.txt", result.FileName);
        Assert.Equal(time, result.ModificationTime);
    }

    private sealed class NonSeekableStream(Stream inner) : Stream {
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
