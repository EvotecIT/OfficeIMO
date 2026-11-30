using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Tests;

public sealed class ManagedDeflateStreamTests {
    [Fact]
    public void CarriesHistoryFromAStoredBlockIntoFixedMatchesAcrossShortReads() {
        var stored = new byte[65535];
        for (int index = 0; index < stored.Length; index++)
            stored[index] = (byte)((index * 31) ^ (index >> 8));

        using var encoded = new MemoryStream();
        // A nonfinal 65535-byte stored block, then a fixed block with two 258-byte matches at distances 32768 and 2.
        byte[] header = { 0, 0xff, 0xff, 0, 0 };
        byte[] fixedBlock = { 0x1b, 0xbd, 0xff, 0x7f, 0x14, 0x02, 0 };
        encoded.WriteByte(0x5a);
        encoded.Write(header, 0, header.Length);
        encoded.Write(stored, 0, stored.Length);
        encoded.Write(fixedBlock, 0, fixedBlock.Length);

        byte[] firstMatch = stored.Skip(stored.Length - 32768).Take(258).ToArray();
        byte[] secondMatch = Enumerable.Range(0, 258).Select(index => firstMatch[256 + index % 2]).ToArray();
        byte[] expected = stored.Concat(firstMatch).Concat(secondMatch).ToArray();
        using var source = new ShortReadMemoryStream(encoded.ToArray()) { Position = 1 };
        using var actual = new MemoryStream();
        using (var inflater = OfficeDeflateStreamValidator.OpenInflateStream(source, expected.Length, default)) {
            var buffer = new byte[76];
            int read;
            while ((read = inflater.Read(buffer, 2, 73)) != 0) actual.Write(buffer, 2, read);
        }

        Assert.Equal(expected, actual.ToArray());
        Assert.False(source.CanRead);
    }

    [Theory]
    [InlineData(2, 1)] // The final Huffman symbol is truncated.
    [InlineData(4, 1)] // The final block is followed by an extra byte in its packed window.
    [InlineData(3, 0)] // The payload produces more than the declared output.
    [InlineData(3, 2)] // The payload ends before the declared output.
    public void RequiresExactPackedAndDecodedLengths(int packedLength, int decodedLength) {
        byte[] compressed = { 0x73, 0x04, 0x00, 0x00 }; // A fixed block with the literal 'A' and its end symbol.
        using var source = new MemoryStream(compressed, 0, packedLength);
        using var inflater = OfficeDeflateStreamValidator.OpenInflateStream(source, decodedLength, default);
        Assert.Throws<InvalidDataException>(() => inflater.CopyTo(Stream.Null));
    }

    private sealed class ShortReadMemoryStream : MemoryStream {
        internal ShortReadMemoryStream(byte[] bytes) : base(bytes) { }

        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(113, count));
    }
}
