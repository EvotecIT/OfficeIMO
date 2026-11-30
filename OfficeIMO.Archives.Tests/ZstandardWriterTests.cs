using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class ZstandardWriterTests {
    [Fact]
    public void MixedBlocksEncodeIncrementallyAndIgnoreWriteBoundaries() {
        byte[] input = MixedBlocks();
        using var whole = new MemoryStream();
        using var fragmented = new MemoryStream();
        ZstandardArchive.Compress(new MemoryStream(input), whole);
        using (Stream writer = ZstandardArchive.CreateWriter(fragmented, leaveOpen: true)) {
            writer.Write(input, 0, 64 * 1024);
            Assert.True(fragmented.Length > 6);
            for (int offset = 64 * 1024; offset < input.Length; offset += 8191) {
                writer.Write(input, offset, Math.Min(8191, input.Length - offset));
                writer.Flush();
            }
        }

        byte[] encoded = whole.ToArray();
        Assert.Equal(encoded, fragmented.ToArray());
        using var sha256 = SHA256.Create();
        string digest = BitConverter.ToString(sha256.ComputeHash(encoded)).Replace("-", "").ToLowerInvariant();
        Assert.Equal("67870d47c992c14ccdaa40272ae51bd753316899fdb6d5beeb9fdd977afdf234", digest);
        // This corpus contains one full incompressible block. A raw-only encoder would exceed this bound.
        Assert.InRange(encoded.Length, 64 * 1024, input.Length / 2);
        using var decoded = new MemoryStream();
        ZstandardReadResult result = ZstandardArchive.Decompress(new MemoryStream(encoded), decoded);
        Assert.Equal(1, result.FrameCount);
        Assert.Equal(input, decoded.ToArray());

        // The final byte belongs to the writer's checksum, so changing it must fail verification.
        encoded[encoded.Length - 1] ^= 0x80;
        ArchiveCorruptionException error = Assert.Throws<ArchiveCorruptionException>(() =>
            ZstandardArchive.Decompress(new MemoryStream(encoded), Stream.Null));
        Assert.Contains("checksum", error.Expected);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(65536)]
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

        Assert.Throws<OperationCanceledException>(() => ZstandardArchive.Compress(input, encoded, cancellation.Token));
        Assert.True(input.CanRead);
        Assert.True(encoded.CanWrite);
        Assert.True(encoded.Length > 6); // Full nonfinal block was written before cancellation.
        Assert.Throws<ArchiveCorruptionException>(() =>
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
