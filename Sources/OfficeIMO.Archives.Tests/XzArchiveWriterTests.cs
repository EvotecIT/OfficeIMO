namespace OfficeIMO.Archives.Tests;

public sealed class XzArchiveWriterTests {
    private const int ChunkSize = 65536;

    [Theory]
    // The empty stream matches native XZ Utils. The stored Block was built independently and accepted by XZ Utils and 7-Zip.
    [InlineData("", 0, "FD377A585A0000016922DE36000000001CDF44219042990D010000000001595A")]
    [InlineData("abc", 1, "FD377A585A0000016922DE360200210108000000D80F23130100026162630000C24124350001170307600CBC9042990D010000000001595A")]
    public void WritesExactEmptyAndSmallStoredStreams(string text, int blocks, string wireHex) {
        byte[] plain = Encoding.ASCII.GetBytes(text);
        using var source = new MemoryStream(plain, writable: false);
        using var packed = new MemoryStream();

        XzArchive.Compress(source, packed, ArchiveCompressionLevel.Fastest, default);

        Assert.Equal(wireHex, BitConverter.ToString(packed.ToArray()).Replace("-", ""));
        Assert.True(source.CanRead);
        Assert.Equal(source.Length, source.Position);
        packed.Position = 0;
        using var restored = new MemoryStream();
        XzReadResult result = XzArchive.Decompress(packed, restored);
        Assert.Equal(1, result.StreamCount);
        Assert.Equal(blocks, result.BlockCount);
        Assert.Equal(XzCheck.Crc32, result.Check);
        Assert.Equal(plain, restored.ToArray());
    }

    [Fact]
    public void CompressedAndStoredResetsAreDeterministicAcrossForwardOnlyPartitions() {
        byte[] plain = MixedInput();
        using var source = new MemoryStream();
        source.WriteByte(0xab);
        source.Write(plain, 0, plain.Length);
        source.Position = 1;
        using var whole = new MemoryStream();
        using var shortReads = new FragmentedInput(plain);
        using var forward = new ForwardOutput();
        using var partialWrites = new ForwardOutput();
        partialWrites.WriteByte(0xcd);

        XzArchive.Compress(source, whole, ArchiveCompressionLevel.Fastest, default);
        XzArchive.Compress(shortReads, forward, ArchiveCompressionLevel.Fastest, default);
        using (Stream writer = XzArchive.CreateWriter(partialWrites, ArchiveCompressionLevel.Fastest, leaveOpen: true)) {
            for (int offset = 0; offset < plain.Length; offset += 997) {
                writer.Write(plain, offset, Math.Min(997, plain.Length - offset));
                writer.Flush();
            }
        }

        byte[] wire = whole.ToArray();
        Assert.Equal(wire, forward.ToArray());
        Assert.Equal(new byte[] { 0xcd }.Concat(wire).ToArray(), partialWrites.ToArray());
        Assert.True(shortReads.CanRead);
        Assert.True(forward.CanWrite);
        Assert.True(partialWrites.CanWrite);
        // The fixed 12-byte Stream and Block Headers lead to an E0 chunk of 65,536 bytes.
        Assert.Equal(0xe0, wire[24]);
        Assert.Equal(ChunkSize, ChunkLength(wire, 25));
        Assert.Equal(0x5d, wire[29]);
        int stored = 30 + ChunkLength(wire, 27);
        Assert.Equal(0x02, wire[stored]);
        Assert.Equal(ChunkSize, ChunkLength(wire, stored + 1));
        Assert.Equal(plain.Skip(ChunkSize).Take(ChunkSize).ToArray(), wire.Skip(stored + 3).Take(ChunkSize).ToArray());
        int last = stored + 3 + ChunkSize;
        Assert.Equal(0xa0, wire[last]);
        Assert.Equal(2675, ChunkLength(wire, last + 1));
        Assert.Equal(0, wire[last + 5 + ChunkLength(wire, last + 3)]);
        Assert.True(wire.Length < plain.Length * 0.6);

        using var decoded = new MemoryStream();
        XzReadResult result = XzArchive.Decompress(new MemoryStream(wire), decoded);
        Assert.Equal(1, result.BlockCount);
        Assert.Equal(plain, decoded.ToArray());
    }

    [Theory]
    [InlineData(ArchiveCompressionLevel.Fastest, 8)]
    [InlineData(ArchiveCompressionLevel.Fast, 16)]
    [InlineData(ArchiveCompressionLevel.Default, 22)]
    [InlineData(ArchiveCompressionLevel.Best, 26)]
    [InlineData(ArchiveCompressionLevel.Smallest, 28)]
    public void LevelsAdvertiseTheirDictionaryAndDecodeMixedData(ArchiveCompressionLevel level, int dictionaryProperty) {
        byte[] plain = MixedInput();
        using var encoded = new MemoryStream();
        XzArchive.Compress(new MemoryStream(plain, writable: false), encoded, level, default);
        Assert.Equal(dictionaryProperty, encoded.GetBuffer()[16]);
        encoded.Position = 0;
        using var decoded = new MemoryStream();
        XzArchive.Decompress(encoded, decoded);
        Assert.Equal(plain, decoded.ToArray());
    }

    [Theory]
    [InlineData(ArchiveCompressionLevel.Fastest)]
    [InlineData(ArchiveCompressionLevel.Default)]
    [InlineData(ArchiveCompressionLevel.Smallest)]
    public void StoredIncompressibleChunkStillServesMatchesToTheNext(ArchiveCompressionLevel level) {
        byte[] noise = new byte[ChunkSize];
        new Random(907).NextBytes(noise);
        byte[] plain = noise.Concat(noise).ToArray();
        using var encoded = new MemoryStream();
        XzArchive.Compress(new MemoryStream(plain, writable: false), encoded, level, default);
        Assert.InRange(encoded.Length, ChunkSize, ChunkSize + 1024);
        encoded.Position = 0;
        using var decoded = new MemoryStream();
        XzArchive.Decompress(encoded, decoded);
        Assert.Equal(plain, decoded.ToArray());
    }

    [Fact]
    public void DictionaryRebaseKeepsMatchesWithinTheWindow() {
        const int mib = 1024 * 1024;
        const int sampleSize = 8192;
        var source = new byte[17 * mib + sampleSize];
        var sample = new byte[sampleSize];
        new Random(463).NextBytes(sample);
        sample.CopyTo(source, 15 * mib);
        sample.CopyTo(source, 17 * mib);
        byte[] matched = Encode();
        new Random(321).NextBytes(sample);
        sample.CopyTo(source, 17 * mib);
        Assert.True(matched.Length + 4000 < Encode().Length);

        byte[] Encode() {
            using var packed = new MemoryStream();
            XzArchive.Compress(new MemoryStream(source, writable: false), packed);
            return packed.ToArray();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FailedReadOrCancellationAtEofDoesNotCompleteAnEmittedBlock(bool cancelAtEof) {
        using var cancellation = new CancellationTokenSource();
        using var source = new FailingInput(cancelAtEof ? cancellation : null);
        using var output = new ForwardOutput();

        if (cancelAtEof)
            Assert.ThrowsAny<OperationCanceledException>(() => XzArchive.Compress(source, output, ArchiveCompressionLevel.Fastest, cancellation.Token));
        else
            Assert.Throws<IOException>(() => XzArchive.Compress(source, output, ArchiveCompressionLevel.Fastest, default));

        Assert.True(source.CanRead);
        Assert.True(output.CanWrite);
        Assert.True(output.ToArray().Length > 24);
        Assert.Throws<ArchiveCorruptionException>(() => XzArchive.Decompress(new MemoryStream(output.ToArray()), Stream.Null));
    }

    [Fact]
    public void FlushFailureAbortsTheWritableStreamAndDoesNotAppendATrailer() {
        using var output = new FailingFlushOutput();
        Stream writer = XzArchive.CreateWriter(output, leaveOpen: true);
        writer.Write(new byte[ChunkSize], 0, ChunkSize);
        long length = output.Length;

        Assert.Throws<IOException>(() => writer.Flush());
        Assert.False(writer.CanWrite);
        Assert.Throws<InvalidOperationException>(() => writer.WriteByte(1));
        writer.Dispose();

        Assert.Equal(length, output.Length);
        Assert.True(output.CanWrite);
    }

    [Fact]
    public void DisposingTheWriterFinishesAndClosesItsOwnedDestination() {
        var destination = new MemoryStream();
        using (Stream writer = XzArchive.CreateWriter(destination)) writer.WriteByte(0x42);

        Assert.False(destination.CanWrite);
        using var output = new MemoryStream();
        XzArchive.Decompress(new MemoryStream(destination.ToArray()), output);
        Assert.Equal(new byte[] { 0x42 }, output.ToArray());
    }

    [Theory]
    [InlineData(32, "Crc32 check")]
    [InlineData(40, "index CRC32")]
    [InlineData(44, "stream footer CRC32")]
    public void AlteredChecksOnWrittenStreamsAreRejectedAtTheCorrectField(int offset, string structure) {
        using var packed = new MemoryStream();
        XzArchive.Compress(new MemoryStream(Encoding.ASCII.GetBytes("abc")), packed);
        byte[] damaged = packed.ToArray();
        damaged[offset] ^= 1;

        var error = Assert.Throws<ArchiveCorruptionException>(() => XzArchive.Decompress(new MemoryStream(damaged), Stream.Null));

        Assert.Equal("xz", error.Format);
        Assert.Equal(offset, error.Offset);
        Assert.Contains(structure, error.Expected);
    }

    private static int ChunkLength(byte[] wire, int offset) => (wire[offset] << 8) + wire[offset + 1] + 1;

    private static byte[] MixedInput() {
        var input = new byte[2 * ChunkSize + 2675];
        uint state = 0x73A5D801;
        for (int index = ChunkSize; index < 2 * ChunkSize; index++) {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            input[index] = (byte)state;
        }
        for (int index = 2 * ChunkSize; index < input.Length; index++) input[index] = (byte)(index % 19);
        return input;
    }

    private sealed class FragmentedInput : MemoryStream {
        internal FragmentedInput(byte[] input) : base(input, writable: false) { }
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, 211));
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    }

    private sealed class ForwardOutput : Stream {
        private readonly MemoryStream _buffer = new();

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => _buffer.CanWrite;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => _buffer.Write(buffer, offset, count);
        public override void Flush() => _buffer.Flush();
        internal byte[] ToArray() => _buffer.ToArray();

        protected override void Dispose(bool disposing) {
            if (disposing) _buffer.Dispose();
            base.Dispose(disposing);
        }
    }

    private sealed class FailingInput : MemoryStream {
        private readonly CancellationTokenSource? _cancelAtEof;

        internal FailingInput(CancellationTokenSource? cancelAtEof) : base(new byte[ChunkSize], writable: false) =>
            _cancelAtEof = cancelAtEof;

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            if (read != 0) return read;
            if (_cancelAtEof == null) throw new IOException("Cannot read the rest of the input.");
            _cancelAtEof.Cancel();
            return 0;
        }
    }

    private sealed class FailingFlushOutput : MemoryStream {
        public override void Flush() => throw new IOException("Cannot flush destination.");
    }
}
