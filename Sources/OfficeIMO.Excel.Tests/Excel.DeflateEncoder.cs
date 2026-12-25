using System.IO.Compression;
using OfficeIMO.Excel;
using OfficeIMO.SharedSource.Packaging;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        // Region edges: the first region holds 160 KiB, each later one 128 KiB more.
        [Theory]
        [InlineData(0)]
        [InlineData(1)]
        [InlineData(163_839)]
        [InlineData(163_840)]
        [InlineData(163_841)]
        [InlineData(294_912)]
        [InlineData(3_000_017)]
        public void DeflateEncoder_RoundTripsWithTheInputCrcAndTheSameBytesWhereverRegionsRun(int length) {
            byte[] input = CreateDeflateInput(length);
            (byte[] inline, uint inlineCrc) = Deflate(input, background: false);
            (byte[] background, uint backgroundCrc) = Deflate(input, background: true);

            Assert.Equal(inline, background);
            // The pooled match tables still hold another part's positions; the bytes must not depend on them.
            byte[] other = CreateDeflateInput(length + 4_099);
            Array.Reverse(other);
            Deflate(other, background: false);
            Assert.Equal(inline, Deflate(input, background: false).Compressed);
            uint expectedCrc = BitwiseCrc32(input);
            Assert.Equal(expectedCrc, inlineCrc);
            Assert.Equal(expectedCrc, backgroundCrc);
            Assert.Equal(input, Inflate(inline));
        }

        // Fibonacci counts give the deepest Huffman tree, past the 15 bits deflate allows a code.
        [Fact]
        public void DeflateEncoder_RoundTripsWhenCodesReachTheLengthLimit() {
            var values = new List<byte>();
            for (int symbol = 0, count = 1, next = 2; symbol < 16; symbol++) {
                for (int i = 0; i < count; i++) values.Add((byte)(symbol * 11));
                (count, next) = (next, count + next);
            }
            byte[] input = values.ToArray();
            uint state = 2;
            for (int i = input.Length - 1; i > 0; i--) {
                state = state * 1_664_525 + 1_013_904_223;
                int other = (int)((state >> 8) % (uint)(i + 1));
                (input[i], input[other]) = (input[other], input[i]);
            }
            // Swap later bytes in until no seven bytes repeat: the encoder then finds no match that would flatten the counts.
            var seen = new HashSet<ulong>();
            ulong window = 0;
            for (int i = 0; i < input.Length; i++) {
                for (int other = i; other < input.Length; other++) {
                    ulong next = ((window << 8) | input[other]) & 0xFF_FFFF_FFFF_FFFF;
                    if (i >= 6 && !seen.Add(next)) continue;
                    (input[i], input[other]) = (input[other], input[i]);
                    window = next;
                    break;
                }
            }

            (byte[] compressed, _) = Deflate(input, background: false);

            Assert.Equal(input, Inflate(compressed));
            // Codes fitted to these counts spend under 3 bits a byte; the fixed codes need at least 8 for each literal.
            Assert.True(compressed.Length < input.Length / 2, $"{compressed.Length} of {input.Length} bytes");
        }

        [Fact]
        public void DeflateEncoder_SurfacesADestinationFailureAndStillReleasesRunningRegions() {
            byte[] input = CreateDeflateInput(2_000_000);
            var destination = new FailingDeflateDestination();
            var encoder = new OfficeDeflateEncoder(destination, background: true);
            IOException error = Assert.Throws<IOException>(() => {
                encoder.Write(input);
                encoder.Finish();
            });
            Assert.Same(destination.Failure, error);
            encoder.Dispose();

            // The next part still compresses correctly after the failed one gave back its buffers.
            (byte[] compressed, _) = Deflate(input, background: true);
            Assert.Equal(input, Inflate(compressed));
        }

        [Fact]
        public void DeflateEncoder_DisposeWithoutFinishWaitsForQueuedRegions() {
            byte[] input = CreateDeflateInput(1_500_000);
            var destination = new MemoryStream();
            using (var encoder = new OfficeDeflateEncoder(destination, background: true)) encoder.Write(input);

            (byte[] compressed, _) = Deflate(input, background: true);
            Assert.Equal(input, Inflate(compressed));
        }

        private static (byte[] Compressed, uint Crc) Deflate(byte[] input, bool background) {
            var output = new MemoryStream();
            using var encoder = new OfficeDeflateEncoder(output, background);
            // Uneven writes cross region edges in the middle of a call.
            for (int offset = 0; offset < input.Length; offset += 70_001)
                encoder.Write(new ReadOnlySpan<byte>(input, offset, Math.Min(70_001, input.Length - offset)));
            encoder.Finish();
            Assert.Equal(input.Length, encoder.Size);
            return (output.ToArray(), encoder.Crc);
        }

        // An independent bit-at-a-time CRC-32 (ISO-HDLC), the value ZIP stores.
        private static uint BitwiseCrc32(byte[] bytes) {
            uint crc = 0xFFFF_FFFFU;
            foreach (byte value in bytes) {
                crc ^= value;
                for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB8_8320U : crc >> 1;
            }
            return ~crc;
        }

        private static byte[] Inflate(byte[] compressed) {
            using var inflater = new DeflateStream(new MemoryStream(compressed), CompressionMode.Decompress);
            var result = new MemoryStream();
            inflater.CopyTo(result);
            return result.ToArray();
        }

        // Repetitive rows with changing numbers, like worksheet XML, followed by bytes that do not compress.
        private static byte[] CreateDeflateInput(int length) {
            var input = new byte[length];
            var random = new Random(1951);
            int position = 0, row = 0;
            while (position < length * 3 / 4) {
                byte[] line = System.Text.Encoding.ASCII.GetBytes($"<row r=\"{row}\"><c r=\"A{row}\"><v>{row * 7919 % 100_003}</v></c></row>");
                int count = Math.Min(line.Length, length - position);
                Array.Copy(line, 0, input, position, count);
                position += count;
                row++;
            }
            // .NET Framework has only the array overload of NextBytes.
            var tail = new byte[length - position];
            random.NextBytes(tail);
            Array.Copy(tail, 0, input, position, tail.Length);
            return input;
        }

        private sealed class FailingDeflateDestination : MemoryStream {
            internal IOException Failure { get; } = new("Destination write failure.");
            public override void Write(byte[] buffer, int offset, int count) => throw Failure;
        }
    }
}
