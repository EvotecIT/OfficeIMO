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

#if NET8_0_OR_GREATER
    [Fact]
    public void AStreamDisposedTwiceGivesItsBuffersBackOnce() {
        byte[] compressed = { 0x73, 0x04, 0x00, 0x00 };
        Stream inflater = OfficeDeflateStreamValidator.OpenInflateStream(new MemoryStream(compressed), 1, default);
        Assert.Equal('A', inflater.ReadByte());
        inflater.Dispose();
        inflater.Dispose();

        Assert.Throws<ObjectDisposedException>(() => inflater.ReadByte());
        // Content this small uses the pool's 16-byte arrays. An array returned twice would be handed to two users.
        byte[][] rented = Enumerable.Range(0, 8).Select(_ => System.Buffers.ArrayPool<byte>.Shared.Rent(16)).ToArray();
        Assert.Equal(rented.Length, rented.Distinct().Count());
    }

    [Fact]
    [Trait("Category", "Performance")]
    public void CheckingAStreamReusesItsInputBuffer() {
        var writer = new FixedDeflateWriter();
        for (int index = 0; index < 100_000; index++) writer.Literal((byte)index);
        (byte[] compressed, byte[] data) = writer.Finish();
        byte[] damaged = (byte[])compressed.Clone();
        damaged[0] = 0x07; // A reserved block type.
        using MemoryStream valid = new(compressed), invalid = new(damaged);
        Check();
        long before = GC.GetAllocatedBytesForCurrentThread();
        for (int run = 0; run < 50; run++) Check();
        long perRun = (GC.GetAllocatedBytesForCurrentThread() - before) / 50;
        // Three checks used to leave a buffer of 128 KB each to the garbage collector.
        Assert.True(perRun < 100_000, $"Three checks allocated {perRun} bytes.");

        void Check() {
            Assert.True(OfficeDeflateStreamValidator.TryValidateExact(valid, data.Length));
            Assert.True(OfficeDeflateStreamValidator.TryMeasure(valid, compressed.Length, data.Length, out _, out _, out _));
            Assert.False(OfficeDeflateStreamValidator.TryValidateExact(invalid, data.Length));
        }
    }
#endif

    [Fact]
    public void ReadsTheOldestHistoryRightAfterAShortMatchOnceTheHistoryHasWrapped() {
        // One random 32 KiB window of literals, then repeated units: 20 literals, a 17-byte match at distance 20 and a
        // 50-byte match at distance 32766. Each long match starts reading two bytes past the short match's end, where
        // the oldest window bytes must still be intact.
        var random = new Random(5);
        var writer = new FixedDeflateWriter();
        for (int index = 0; index < 32768; index++) writer.Literal((byte)random.Next(256));
        for (int unit = 0; unit < 360; unit++) {
            for (int index = 0; index < 20; index++) writer.Literal((byte)random.Next(256));
            writer.Match(17, 20);
            writer.Match(50, 32766);
        }
        (byte[] compressed, byte[] data) = writer.Finish();

        Assert.True(OfficeDeflateStreamValidator.TryMeasure(new MemoryStream(compressed), compressed.Length, data.Length,
            out long consumed, out long measured, out bool exceeded));
        Assert.Equal((compressed.Length, data.Length, false), (consumed, measured, exceeded));
        Assert.False(OfficeDeflateStreamValidator.TryMeasure(new MemoryStream(compressed), compressed.Length, data.Length - 1,
            out _, out _, out exceeded));
        Assert.True(exceeded);

        using var source = new ShortReadMemoryStream(compressed);
        using var actual = new MemoryStream();
        using (var inflater = OfficeDeflateStreamValidator.OpenInflateStream(source, data.Length, default)) {
            var buffer = new byte[4099];
            int read;
            while ((read = inflater.Read(buffer, 0, buffer.Length)) != 0) actual.Write(buffer, 0, read);
        }
        Assert.Equal(data, actual.ToArray());
    }

    // Writes one final fixed-Huffman block (RFC 1951, 3.2.6) from literals and matches, tracking the decoded bytes.
    private sealed class FixedDeflateWriter {
        private static readonly int[] LengthBases = { 3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258 };
        private static readonly int[] DistanceBases = { 1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577 };
        private readonly MemoryStream _bytes = new();
        private readonly List<byte> _data = new();
        private ulong _bits;
        private int _count;

        internal FixedDeflateWriter() => Bits(0b011, 3); // Final block, fixed codes.

        internal void Literal(byte value) {
            if (value < 144) Code(0x30 + value, 8); else Code(0x190 + value - 144, 9);
            _data.Add(value);
        }

        internal void Match(int length, int distance) {
            int lengthCode = Array.FindLastIndex(LengthBases, value => value <= length);
            int symbol = 257 + lengthCode;
            if (symbol < 280) Code(symbol - 256, 7); else Code(0xc0 + symbol - 280, 8);
            Bits(length - LengthBases[lengthCode], lengthCode is < 8 or 28 ? 0 : (lengthCode - 4) / 4);
            int distanceCode = Array.FindLastIndex(DistanceBases, value => value <= distance);
            Code(distanceCode, 5);
            Bits(distance - DistanceBases[distanceCode], distanceCode < 4 ? 0 : (distanceCode - 2) / 2);
            for (int index = 0; index < length; index++) _data.Add(_data[_data.Count - distance]);
        }

        internal (byte[] Compressed, byte[] Data) Finish() {
            Code(0, 7); // End of block.
            Bits(0, (8 - _count % 8) % 8);
            return (_bytes.ToArray(), _data.ToArray());
        }

        // Huffman codes go most significant bit first.
        private void Code(int code, int length) {
            int reversed = 0;
            for (int bit = 0; bit < length; bit++) reversed |= ((code >> bit) & 1) << (length - 1 - bit);
            Bits(reversed, length);
        }

        private void Bits(int value, int length) {
            _bits |= (ulong)value << _count;
            _count += length;
            while (_count >= 8) {
                _bytes.WriteByte((byte)_bits);
                _bits >>= 8;
                _count -= 8;
            }
        }
    }

    private sealed class ShortReadMemoryStream : MemoryStream {
        internal ShortReadMemoryStream(byte[] bytes) : base(bytes) { }

        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(113, count));
    }
}
