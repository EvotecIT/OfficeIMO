using System.IO.Compression;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Tests;

public sealed class ZipDeflateInflationTests {
    [Theory]
    [InlineData(0, 1)]
    [InlineData(1, 1)]
    [InlineData(272, 17)]
    [InlineData(273, 17)]
    [InlineData(4097, 3)]
    [InlineData(32769, 32768)]
    [InlineData(65537, 7)]
    [InlineData(131073, 31)]
    public void BoundedInflationPreservesLogicalOutputAndPublishedPrefixes(int length, int period) {
        byte[] expected = new byte[length];
        for (int index = 0; index < length; index++) {
            int value = index % period;
            expected[index] = (byte)((value * 37) ^ (value >> 8));
        }

        foreach (CompressionLevel level in new[] {
            CompressionLevel.NoCompression, CompressionLevel.Fastest, CompressionLevel.Optimal
        }) {
            byte[] compressed = Compress(expected, level);
            byte[] input = Enumerable.Repeat((byte)0x9d, compressed.Length + 8).ToArray();
            compressed.CopyTo(input, 3);
            byte[] output = Enumerable.Repeat((byte)0xa5, length + 32).ToArray();
            int published = 0;

            Assert.True(OfficeDeflateStreamValidator.TryInflateExact(
                input, 3, compressed.Length, output, length, written => {
                    Assert.InRange(written, published + 1, length);
                    Assert.True(expected.AsSpan(0, written).SequenceEqual(output.AsSpan(0, written)));
                    published = written;
                }));
            Assert.True(expected.AsSpan().SequenceEqual(output.AsSpan(0, length)));
            Assert.All(output.Skip(length), value => Assert.Equal((byte)0xa5, value));

            Assert.False(OfficeDeflateStreamValidator.TryInflateExact(
                input, 3, compressed.Length + 1, output, length, null));
            if (length == 0) continue;
            output.AsSpan().Fill(0xa5);
            Assert.False(OfficeDeflateStreamValidator.TryInflateExact(
                input, 3, compressed.Length, output, length - 1, null));
            Assert.All(output.Skip(length - 1), value => Assert.Equal((byte)0xa5, value));
        }
    }

    [Fact]
    public void WideMatchCopiesPreserveTheLogicalOutputTail() {
        // Independent raw DEFLATE: a repeated 16-byte pattern, then empty blocks.
        // The following blocks retain lookahead while the last wide match reaches the output boundary.
        byte[] compressed = {
            0x62, 0x50, 0xf5, 0xca, 0x9f, 0xb2, 0xf3, 0x1e, 0xb3, 0x86, 0x6f, 0xd1, 0xf4, 0x3d, 0x0f, 0xd9,
            0xb4, 0x19, 0x46, 0x3c, 0x1f, 0x00, 0x00, 0x00, 0xff, 0xff, 0x00, 0x00, 0x00, 0xff, 0xff, 0x00,
            0x00, 0x00, 0xff, 0xff, 0x01, 0x00, 0x00, 0xff, 0xff
        };
        byte[] expected = Enumerable.Range(0, 274).Select(index => (byte)((index % 16) * 37)).ToArray();
        using (var bcl = new DeflateStream(new MemoryStream(compressed), CompressionMode.Decompress)) {
            using var decoded = new MemoryStream();
            bcl.CopyTo(decoded);
            Assert.Equal(expected, decoded.ToArray());
        }
        byte[] output = Enumerable.Repeat((byte)0xa5, expected.Length + 32).ToArray();
        Assert.True(OfficeDeflateStreamValidator.TryInflateExact(
            compressed, 0, compressed.Length, output, expected.Length, null));
        Assert.True(expected.AsSpan().SequenceEqual(output.AsSpan(0, expected.Length)));
        Assert.All(output.Skip(expected.Length), value => Assert.Equal((byte)0xa5, value));
    }

    [Fact]
    public void PreallocatedGzipOutputChecksChecksumAndFallsBackForConcatenatedMembers() {
        byte[] expected = new byte[65536];
        new Random(631).NextBytes(expected);
        using var source = new MemoryStream();
        using (var compressor = new GZipStream(source, CompressionLevel.Optimal, leaveOpen: true))
            compressor.Write(expected, 0, expected.Length);
        byte[] packed = source.ToArray();
        using var output = new MemoryStream(2 * expected.Length);
        GZipArchive.Decompress(new MemoryStream(packed.Concat(packed).ToArray()), output);
        Assert.Equal(expected.Concat(expected).ToArray(), output.ToArray());
        output.SetLength(0);
        GZipArchive.Decompress(new MemoryStream(packed), output);
        Assert.Equal(expected, output.ToArray());
        output.SetLength(0);
        packed[packed.Length - 8] ^= 1;
        Assert.Throws<OfficeInvalidFileException>(() => GZipArchive.Decompress(new MemoryStream(packed), output));
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void GzipDecompressesInPlaceWhenTheInputSharesTheOutputArray(bool visible) {
        byte[] expected = new byte[65536];
        new Random(632).NextBytes(expected);
        using var source = new MemoryStream();
        using (var compressor = new GZipStream(source, CompressionLevel.Optimal, leaveOpen: true))
            compressor.Write(expected, 0, expected.Length);
        byte[] packed = source.ToArray().Concat(source.ToArray()).ToArray();
        // The input sits at the end, just far enough ahead that the content written from the start never catches up with it.
        byte[] shared = new byte[64].Concat(packed).ToArray();
        using var output = new MemoryStream(shared, 0, shared.Length, writable: true, publiclyVisible: true);
        output.SetLength(0);

        GZipArchive.Decompress(new MemoryStream(shared, 64, packed.Length, writable: false, publiclyVisible: visible), output);

        Assert.Equal(expected.Concat(expected).ToArray(), output.ToArray());
    }

    [Fact]
    public void ConcatenatedGzipChargesTheExactAttemptBeforeFallback() {
        byte[] plain = new byte[4096];
        using var source = new MemoryStream();
        using (var compressor = new GZipStream(source, CompressionLevel.Optimal, leaveOpen: true))
            compressor.Write(plain, 0, plain.Length);
        byte[] member = source.ToArray();
        byte[] joined = member.Concat(member).ToArray();
        long scan = 2L * (member.Length - 18 + plain.Length);
        long attempt = joined.Length - 18 + plain.Length;
        using var output = new MemoryStream(2 * plain.Length);
        var options = new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = scan + attempt - 1 };
        var error = Assert.Throws<OfficeLimitExceededException>(() =>
            GZipArchive.Decompress(new MemoryStream(joined), output, options));
        Assert.Equal(nameof(options.MaxDecompressionWorkBytes), error.LimitName);
        output.SetLength(0);
        options.MaxDecompressionWorkBytes++;
        GZipArchive.Decompress(new MemoryStream(joined), output, options);
        Assert.Equal(2 * plain.Length, output.Length);
    }

    private static byte[] Compress(byte[] bytes, CompressionLevel level) {
        using var result = new MemoryStream();
        using (var compressor = new DeflateStream(result, level, leaveOpen: true)) {
            compressor.Write(bytes, 0, bytes.Length);
        }
        // An unwritten BCL stream can emit no payload; this is the RFC 1951 empty stored block.
        return result.Length == 0 ? new byte[] { 1, 0, 0, 0xff, 0xff } : result.ToArray();
    }
}
