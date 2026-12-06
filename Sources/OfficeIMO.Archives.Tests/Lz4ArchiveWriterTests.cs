using System.Buffers.Binary;
using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class Lz4ArchiveWriterTests {
    [Theory]
    [MemberData(nameof(ArchiveDeflateEncoderTests.Levels), MemberType = typeof(ArchiveDeflateEncoderTests))]
    public void WritesIdenticalCompressedFramesAcrossInputChunkingAndFlushes(ArchiveCompressionLevel level) {
        var source = new byte[2 * 65536 + 37];
        for (int index = 0; index < source.Length; index++) source[index] = (byte)(index % 19);
        using var first = new MemoryStream();
        using var second = new MemoryStream();

        Lz4Archive.Compress(new MemoryStream(source), first, level, default);
        using (Stream encoder = Lz4Archive.CreateWriter(second, level, leaveOpen: true)) {
            for (int index = 0; index < source.Length; index += 773) {
                encoder.Write(source, index, Math.Min(773, source.Length - index));
                encoder.Flush();
            }
        }

        Assert.True(first.Length < source.Length / 30);
        byte[] frame = first.ToArray();
        Assert.Equal(frame, second.ToArray());
        using var hash = SHA256.Create();
        if (level == ArchiveCompressionLevel.Fastest)
            Assert.Equal("672E3F92A55017C4BBEC1A11C1815D5AAE489C064FBA6BA6DCACCDA93A14F83F",
                BitConverter.ToString(hash.ComputeHash(frame)).Replace("-", ""));
        using var decoded = new MemoryStream();
        Lz4Archive.Decompress(new MemoryStream(frame), decoded);
        Assert.Equal(source, decoded.ToArray());
    }

    [Fact]
    public void StoresAnIncompressibleBlockWithoutExpansion() {
        byte[] fixture = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentLz4", "raw.lz4"));
        byte[] source = fixture.Skip(11).Take(4096).ToArray();
        using var output = new MemoryStream();

        Lz4Archive.Compress(new MemoryStream(source), output);

        byte[] frame = output.ToArray();
        Assert.Equal(0x80001000U, BinaryPrimitives.ReadUInt32LittleEndian(frame.AsSpan(7)));
        Assert.Equal(source, frame.Skip(11).Take(4096));
        using var decoded = new MemoryStream();
        Lz4Archive.Decompress(new MemoryStream(frame), decoded);
        Assert.Equal(source, decoded.ToArray());
    }

    [Fact]
    public void LinkedBlocksCanMatchBytesFromAnEarlierRawBlock() {
        const int block = 256 * 1024;
        byte[] source = LinkedBlockInput();
        using var encoded = new MemoryStream();
        Lz4Archive.Compress(new MemoryStream(source, writable: false), encoded);
        byte[] wire = encoded.ToArray();
        Assert.Equal(0, wire[4] & 0x20);
        Assert.Equal((uint)block | 0x80000000u, BinaryPrimitives.ReadUInt32LittleEndian(wire.AsSpan(7)));
        Assert.InRange(BinaryPrimitives.ReadUInt32LittleEndian(wire.AsSpan(15 + block)), 1u, 1024u);
        encoded.Position = 0;
        using var decoded = new MemoryStream();
        Lz4Archive.Decompress(encoded, decoded);
        Assert.Equal(source, decoded.ToArray());
    }

    internal static byte[] LinkedBlockInput() {
        const int block = 256 * 1024;
        const int tail = 60 * 1024;
        var source = new byte[block + tail];
        new Random(463).NextBytes(source);
        Buffer.BlockCopy(source, block - tail, source, block, tail);
        return source;
    }

    [Fact]
    public void EmptySourceWritesACompleteChecksummedFrame() {
        using var compressed = new MemoryStream();

        Lz4Archive.Compress(new MemoryStream(), compressed, ArchiveCompressionLevel.Fastest, default);

        Assert.Equal(new byte[] { 0x04, 0x22, 0x4D, 0x18, 0x74, 0x40, 0xBD, 0, 0, 0, 0, 0x05, 0x5D, 0xCC, 0x02 },
            compressed.ToArray());
        compressed.Position = 0;
        Assert.Equal(0, Lz4Archive.Decompress(compressed, Stream.Null).Length);
    }
}
