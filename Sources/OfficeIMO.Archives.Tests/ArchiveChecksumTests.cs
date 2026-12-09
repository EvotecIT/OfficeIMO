using System.Text;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.Tests;

/// <summary>The public checksums match their published check values and give the same result however the input is split.</summary>
public sealed class ArchiveChecksumTests {
    private static readonly byte[] Check = Encoding.ASCII.GetBytes("123456789");

    [Fact]
    public void ChecksumsMatchTheirPublishedCheckValues() {
        // Check values from the CRC catalogue (CRC-32/ISO-HDLC, CRC-32/ISCSI, CRC-64/XZ), RFC 1950 and the xxHash test vectors.
        Assert.Equal(0xCBF43926U, Crc32.Hash(Check));
        Assert.Equal(0xE3069283U, Crc32C.Hash(Check));
        Assert.Equal(0x995DC9BBDF1939FAUL, Crc64.Hash(Check));
        Assert.Equal(0x091E01DEU, Adler32.Hash(Check));
        Assert.Equal(0x02CC5D05U, XxHash32.Hash(ReadOnlySpan<byte>.Empty));
        Assert.Equal(0xEF46DB3751D8E999UL, XxHash64.Hash(ReadOnlySpan<byte>.Empty));
        Assert.Equal(0x32D153FFU, XxHash32.Hash(Encoding.ASCII.GetBytes("abc")));
        Assert.Equal(0x44BC2CF5AD770999UL, XxHash64.Hash(Encoding.ASCII.GetBytes("abc")));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(7)]
    [InlineData(16)]
    [InlineData(33)]
    [InlineData(5552)]
    public void IncrementalAppendMatchesTheOneShotHash(int piece) {
        var data = new byte[20_000];
        for (int index = 0; index < data.Length; index++) data[index] = unchecked((byte)(index * 131 + 7));
        var crc32 = new Crc32(); var crc32C = new Crc32C(); var crc64 = new Crc64(); var adler = new Adler32();
        var xx32 = new XxHash32(seed: 17); var xx64 = new XxHash64(seed: 17);
        for (int offset = 0; offset < data.Length; offset += piece) {
            ReadOnlySpan<byte> slice = data.AsSpan(offset, Math.Min(piece, data.Length - offset));
            crc32.Append(slice); crc32C.Append(slice); crc64.Append(slice); adler.Append(slice); xx32.Append(slice); xx64.Append(slice);
        }

        Assert.Equal(Crc32.Hash(data), crc32.GetCurrentHash());
        Assert.Equal(Crc32C.Hash(data), crc32C.GetCurrentHash());
        Assert.Equal(Crc64.Hash(data), crc64.GetCurrentHash());
        Assert.Equal(Adler32.Hash(data), adler.GetCurrentHash());
        Assert.Equal(XxHash32.Hash(data, 17), xx32.GetCurrentHash());
        Assert.Equal(XxHash64.Hash(data, 17), xx64.GetCurrentHash());
        Assert.NotEqual(XxHash32.Hash(data), XxHash32.Hash(data, 17));
    }

    [Fact]
    public void Crc32CMatchesABitwiseDefinitionOnLongInput() {
        var data = new byte[1000];
        for (int index = 0; index < data.Length; index++) data[index] = unchecked((byte)(index * 29 + 3));
        uint crc = uint.MaxValue;
        foreach (byte value in data) {
            crc ^= value;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? (crc >> 1) ^ 0x82F63B78U : crc >> 1;
        }

        Assert.Equal(~crc, Crc32C.Hash(data));
    }

    [Fact]
    public void ResetStartsAgain() {
        var hash = new XxHash64();
        hash.Append(Check);
        hash.Reset();
        Assert.Equal(XxHash64.Hash(ReadOnlySpan<byte>.Empty), hash.GetCurrentHash());
    }
}
