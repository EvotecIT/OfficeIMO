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

    // Records whose fields repeat only in short pieces from far back, where taking the longest match costs more than it saves.
    [Theory]
    [InlineData(ArchiveCompression.Zstandard)]
    [InlineData(ArchiveCompression.Brotli)]
    public void BestIsNotLargerThanTheDefault(ArchiveCompression method) {
        var random = new Random(7);
        var text = new StringBuilder();
        for (int row = 0; row < 40_000; row++) text.Append(row).Append(',').Append(random.Next(1_000_000)).Append(',').Append(random.Next(100)).Append('\n');
        byte[] content = Encoding.ASCII.GetBytes(text.ToString());

        long[] sizes = new[] { ArchiveCompressionLevel.Default, ArchiveCompressionLevel.Best }.Select(level => {
            using var packed = new MemoryStream();
            ArchiveCodec.Compress(new MemoryStream(content), packed, method, new ArchiveCompressionOptions { CompressionLevel = level });
            packed.Position = 0;
            using var plain = new MemoryStream();
            ArchiveCodec.Decompress(packed, plain, new ArchiveDecompressionOptions { Method = method });
            Assert.Equal(content, plain.ToArray());
            return packed.Length;
        }).ToArray();
        Assert.True(sizes[1] <= sizes[0], $"Best {sizes[1]}, Default {sizes[0]}");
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
