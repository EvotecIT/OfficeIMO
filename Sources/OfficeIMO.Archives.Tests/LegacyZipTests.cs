using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Tests;

public sealed class LegacyZipTests {
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    [InlineData(6)]
    public void ReadsLegacyMethodsAndVerifiesContentBeforeCopy(int method) {
        byte[] expected = "ABABAB"u8.ToArray();
        byte[] packed = Payload(method);
        using var valid = ArchiveReader.Open(Member(method, packed, expected));
        Assert.Equal((ushort)method, Assert.Single(valid.Entries).RawCompression);
        Assert.Equal(expected, Assert.Single(valid.ReadFiles()).Bytes.ToArray());
        expected[0] ^= 1;
        using var corrupt = ArchiveReader.Open(Member(method, packed, expected));
        using var output = new MemoryStream();
        Assert.Throws<OfficeInvalidFileException>(() => corrupt.CopyTo(0, output));
        Assert.Equal(0, output.Length);
        using var truncated = ArchiveReader.Open(Member(method, packed.Take(packed.Length - 1).ToArray(), "ABABAB"u8.ToArray()));
        Assert.Throws<OfficeInvalidFileException>(() => truncated.CopyTo(0, output));
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(5)]
    [InlineData(6)]
    public void ReadsLegacyMethodsUnderZipCrypto(int method) {
        byte[] expected = "ABABAB"u8.ToArray();
        byte[] packed = ZipEncryptionTests.EncryptZipCrypto(Payload(method), OfficeCrc32.Compute(expected, 0, expected.Length), "secret");
        using var archive = ArchiveReader.Open(Member(method, packed, expected, flags: 1), new ArchiveReaderOptions { Password = "secret" });
        Assert.Equal(expected, Assert.Single(archive.ReadFiles()).Bytes.ToArray());
    }

    // Info-ZIP UnZip 6.00 and 7-Zip read the same bytes from these streams. 256, 2 clears the entries without children.
    [Theory]
    [InlineData("ABCBCAAAA", 65, 66, 67, 258, 256, 2, 65, 257)]
    [InlineData("ABCBCAAAAAA", 65, 66, 67, 258, 256, 2, 65, 258, 257)]
    public void ShrinkReadsEntriesThatExtendAClearedCode(string expected, params int[] codes) {
        var packed = new byte[(codes.Length * 9 + 7) / 8];
        for (int bit = 0; bit < codes.Length * 9; bit++)
            packed[bit / 8] |= (byte)((codes[bit / 9] >> (bit % 9) & 1) << (bit % 8));
        using var archive = ArchiveReader.Open(Member(1, packed, Encoding.ASCII.GetBytes(expected)));
        Assert.Equal(expected, Encoding.ASCII.GetString(Assert.Single(archive.ReadFiles()).Bytes.ToArray()));
    }

    // APPNOTE 5.1–5.3. Two literals followed by references to the preceding pair.
    private static byte[] Payload(int method) {
        if (method == 1) {
            ulong codes = 65UL | 66UL << 9 | 257UL << 18 | 257UL << 27;
            return Enumerable.Range(0, 5).Select(i => (byte)(codes >> (8 * i))).ToArray();
        }
        if (method < 6)
            return new byte[192].Concat(new byte[] { 65, 66, 144, 1, 1 }).ToArray();
        // Two uniform 6-bit trees, raw literals, distance 2, length 4.
        ulong bits = 131UL | 133UL << 9 | 1UL << 19 | 63UL << 25 | 47UL << 31;
        return new byte[] { 3, 245, 245, 245, 245, 3, 245, 245, 245, 245 }
            .Concat(Enumerable.Range(0, 5).Select(i => (byte)(bits >> (8 * i)))).ToArray();
    }

    private static MemoryStream Member(int method, byte[] payload, byte[] expected, ushort flags = 0) {
        var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream, Encoding.ASCII, leaveOpen: true);
        void Header() {
            writer.Write((ushort)20);
            writer.Write(flags);
            writer.Write((ushort)method);
            writer.Write(0);
            writer.Write(OfficeCrc32.Compute(expected, 0, expected.Length));
            writer.Write(payload.Length);
            writer.Write(expected.Length);
            writer.Write(1);
        }
        writer.Write(0x04034b50);
        Header();
        writer.Write((byte)'a');
        writer.Write(payload);
        int start = (int)stream.Position;
        writer.Write(0x02014b50);
        writer.Write((ushort)20);
        Header();
        writer.Write(new byte[14]);
        writer.Write((byte)'a');
        writer.Write(0x06054b50);
        writer.Write(0);
        writer.Write(0x00010001);
        writer.Write(47);
        writer.Write(start);
        writer.Write((ushort)0);
        stream.Position = 0;
        return stream;
    }
}
