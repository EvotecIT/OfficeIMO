using System.Security.Cryptography;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.Tests;

public sealed class ZstandardWriterTests {
    [Theory]
    [MemberData(nameof(ArchiveDeflateEncoderTests.Levels), MemberType = typeof(ArchiveDeflateEncoderTests))]
    public void MixedBlocksEncodeIncrementallyAndIgnoreWriteBoundaries(ArchiveCompressionLevel level) {
        byte[] input = MixedBlocks();
        using var whole = new MemoryStream();
        using var fragmented = new MemoryStream();
        ZstandardArchive.Compress(new MemoryStream(input), whole, level, default);
        int block = level == ArchiveCompressionLevel.Fastest ? 64 * 1024 : 128 * 1024;
        using (Stream writer = ZstandardArchive.CreateWriter(fragmented, level, leaveOpen: true)) {
            writer.Write(input, 0, block);
            Assert.True(fragmented.Length > 6);
            for (int offset = block; offset < input.Length; offset += 8191) {
                writer.Write(input, offset, Math.Min(8191, input.Length - offset));
                writer.Flush();
            }
        }

        byte[] encoded = whole.ToArray();
        Assert.Equal(encoded, fragmented.ToArray());
        using var sha256 = SHA256.Create();
        string digest = BitConverter.ToString(sha256.ComputeHash(encoded)).Replace("-", "").ToLowerInvariant();
        if (level == ArchiveCompressionLevel.Default)
            Assert.Equal("275dae251ac806fa8bcdb083746e1bed16530b157a36ce41fa2dd8fa69386427", digest);
        // This corpus contains one full incompressible block. A raw-only encoder would exceed this bound.
        Assert.InRange(encoded.Length, 64 * 1024, input.Length / 2);
        using var decoded = new MemoryStream();
        ZstandardReadResult result = ZstandardArchive.Decompress(new MemoryStream(encoded), decoded);
        Assert.Equal(1, result.FrameCount);
        Assert.Equal(input, decoded.ToArray());

        // The final byte belongs to the writer's checksum, so changing it must fail verification.
        encoded[encoded.Length - 1] ^= 0x80;
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() =>
            ZstandardArchive.Decompress(new MemoryStream(encoded), Stream.Null));
        Assert.Contains("checksum", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFullWindowDistanceIsNotUsedForAMatch() {
        const int window = 64 * 1024;
        var input = new byte[2 * window];
        uint state = 0x7f6a90d1;
        for (int i = 0; i < window; i++) {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            input[i] = input[i + window] = (byte)state;
        }
        using var encoded = new MemoryStream();
        ZstandardArchive.Compress(new MemoryStream(input, writable: false), encoded, ArchiveCompressionLevel.Fastest, default);
        Assert.True(encoded.Length >= input.Length - 2048);
        encoded.Position = 0;
        using var decoded = new MemoryStream();
        ZstandardArchive.Decompress(encoded, decoded, new() { MaxWindowBytes = window });
        Assert.Equal(input, decoded.ToArray());
    }

    [Fact]
    public void SmallestMatchesAcrossRawAndRunLengthBlocks() {
        const int distance = 5 * 1024 * 1024;
        const int block = 128 * 1024;
        byte[] input = new byte[9 * 1024 * 1024];
        uint state = 0x7f6a90d1;
        for (int i = 0; i < block; i++) {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            input[i] = input[distance + i] = (byte)state;
        }
        byte[] compressed = Encode(ArchiveCompressionLevel.Smallest);
        Assert.True(compressed.Length + 100_000 < Encode(ArchiveCompressionLevel.Default).Length);
        using var decoded = new MemoryStream();
        ZstandardArchive.Decompress(new MemoryStream(compressed), decoded);
        Assert.Equal(input, decoded.ToArray());

        byte[] Encode(ArchiveCompressionLevel level) {
            using var output = new MemoryStream();
            ZstandardArchive.Compress(new MemoryStream(input, writable: false), output, level, default);
            return output.ToArray();
        }
    }

    [Theory]
    [InlineData(ArchiveCompressionLevel.Fastest)]
    [InlineData(ArchiveCompressionLevel.Fast)]
    [InlineData(ArchiveCompressionLevel.Default)]
    public void InputLongerThanTheMatchTablesCanAddressRoundTrips(ArchiveCompressionLevel level) {
        // A table entry holds 24 bits of position, so the encoder has to move its positions back on the way.
        byte[] input = FrequentWords((1 << 24) + (1 << 20));
        using var encoded = new MemoryStream();
        ZstandardArchive.Compress(new MemoryStream(input, writable: false), encoded, level, default);
        Assert.True(encoded.Length < input.Length * 2L / 3);
        encoded.Position = 0;
        using var decoded = new MemoryStream();
        ZstandardArchive.Decompress(encoded, decoded);
        Assert.True(input.AsSpan().SequenceEqual(decoded.ToArray()));
    }

    [Theory]
    [InlineData(ArchiveCompressionLevel.Fastest)]
    [InlineData(ArchiveCompressionLevel.Fast)]
    [InlineData(ArchiveCompressionLevel.Default)]
    public void AnEncoderWithALargeWindowKeepsFindingMatchesInLongInput(ArchiveCompressionLevel level) {
        // Dictionary training measures its samples with this window at every level.
        const int block = ZstandardBlockEncoder.MaximumBlockCapacity;
        const int last = (1 << 24) / block;
        byte[] input = FrequentWords((last + 1) * block);
        var encoder = new ZstandardBlockEncoder(1 << 23, block, level);
        int before = 0, encoded = 0;
        for (int index = 0; index <= last; index++) {
            ArraySegment<byte> target = encoder.Input;
            Buffer.BlockCopy(input, index * block, target.Array!, target.Offset, block);
            before = encoded;
            encoded = encoder.Encode(block, uniform: false);
        }
        // The last block starts where a position no longer fits in the 24 bits of a table entry.
        Assert.InRange(encoded, 1, before + before / 20);
    }

    /// <summary>Text of 4096 different words, so that matches are frequent and nearly all of them go through the tables.</summary>
    private static byte[] FrequentWords(int length) {
        byte[] text = new byte[length];
        uint state = 0x2545F491;
        for (int i = 0; i < text.Length;) {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            uint word = (state & 4095) * 2654435761;
            for (int letter = 0; letter < 6 && i < text.Length; letter++) text[i++] = (byte)(word >> (4 * letter));
        }
        return text;
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(131072)]
    public void EmptyInputAndExactBlockBoundaryProduceCompleteFrames(int size) {
        using var input = new MemoryStream(new byte[size]);
        using var encoded = new MemoryStream();
        ZstandardArchive.Compress(input, encoded);

        Assert.True(input.CanRead);
        Assert.True(encoded.CanWrite);
        Assert.Equal(size, ZstandardArchive.Decompress(new MemoryStream(encoded.ToArray()), Stream.Null).Length);
    }

    [Fact]
    public void CancelledCompressionLeavesTheWrittenFrameIncomplete() {
        using var cancellation = new CancellationTokenSource();
        using var input = new CancelOnSecondRead(new byte[128 * 1024], cancellation);
        using var encoded = new MemoryStream();

        Assert.Throws<OperationCanceledException>(() => ZstandardArchive.Compress(input, encoded, ArchiveCompressionLevel.Fastest, cancellation.Token));
        Assert.True(input.CanRead);
        Assert.True(encoded.CanWrite);
        Assert.True(encoded.Length > 6); // Full nonfinal block was written before cancellation.
        Assert.Throws<OfficeInvalidFileException>(() =>
            ZstandardArchive.Decompress(new MemoryStream(encoded.ToArray()), Stream.Null));
    }

    internal static byte[] MixedBlocks() {
        const int block = 64 * 1024;
        var data = new byte[3 * block + 23];
        uint state = 0xB791F3DD;
        for (int i = 0; i < block; i++) {
            data[i] = 0x27;
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            data[i + block] = (byte)state;
        }
        byte[] phrase = Encoding.UTF8.GetBytes("Workloads have repeatable keys and variable data.");
        for (int i = 0; i < block; i++) {
            int column = i % (phrase.Length + 2);
            data[2 * block + i] = column < phrase.Length ? phrase[column] :
                (byte)(i / (phrase.Length + 2) >> (8 * (column - phrase.Length)));
        }
        Encoding.ASCII.GetBytes("short uncompressed tail").CopyTo(data, 3 * block);
        return data;
    }

    private sealed class CancelOnSecondRead : MemoryStream {
        private readonly CancellationTokenSource _cancellation;
        private int _reads;

        internal CancelOnSecondRead(byte[] bytes, CancellationTokenSource cancellation) : base(bytes, writable: false) =>
            _cancellation = cancellation;

        public override int Read(byte[] buffer, int offset, int count) {
            if (++_reads == 2) _cancellation.Cancel();
            return base.Read(buffer, offset, count);
        }
    }
}
