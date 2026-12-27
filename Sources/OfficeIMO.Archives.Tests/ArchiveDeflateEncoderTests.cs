using System.IO.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveDeflateEncoderTests {
    public static TheoryData<string, ArchiveCompressionLevel> Shapes {
        get {
            var cases = new TheoryData<string, ArchiveCompressionLevel>();
            foreach (ArchiveCompressionLevel level in Enum.GetValues(typeof(ArchiveCompressionLevel))) {
                foreach (string shape in new[] { "empty", "one", "high", "text", "random", "runs", "mixed" })
                    cases.Add(shape, level);
            }
            return cases;
        }
    }

    public static TheoryData<ArchiveCompressionLevel> Levels {
        get {
            var cases = new TheoryData<ArchiveCompressionLevel>();
            foreach (ArchiveCompressionLevel level in Enum.GetValues(typeof(ArchiveCompressionLevel))) cases.Add(level);
            return cases;
        }
    }

    [Theory]
    [MemberData(nameof(Shapes))]
    public void EncodedStreamsDecodeExactlyWithTheRuntimeAndTheStrictValidator(string shape, ArchiveCompressionLevel level) {
        byte[] input = Sample(shape);
        byte[] encoded = Encode(input, Math.Max(1, input.Length), level);

        Assert.True(OfficeDeflateStreamValidator.TryValidateExact(encoded, 0, encoded.Length, input.Length));
        using var inflater = new DeflateStream(new MemoryStream(encoded), CompressionMode.Decompress);
        using var output = new MemoryStream();
        inflater.CopyTo(output);
        Assert.Equal(input, output.ToArray());
        using var gzip = new MemoryStream();
        GZipArchive.Compress(new MemoryStream(input, writable: false), gzip, new() { CompressionLevel = level });
        gzip.Position = 0;
        output.SetLength(0);
        GZipArchive.Decompress(gzip, output);
        Assert.Equal(input, output.ToArray());
        if (shape == "runs") Assert.True(encoded.Length < input.Length / 50);
        if (shape == "random") Assert.True(encoded.Length <= input.Length + input.Length / 1000 + 16);
    }

    [Theory]
    [MemberData(nameof(Levels))]
    public void OutputDoesNotDependOnWriteChunking(ArchiveCompressionLevel level) {
        byte[] input = Sample("mixed");
        byte[] expected = Encode(input, input.Length, level);
        foreach (int chunk in new[] { 1, 7, 65536 })
            Assert.Equal(expected, Encode(input, chunk, level));
    }

    [Theory]
    [MemberData(nameof(Levels))]
    public void ARestartedEncoderWritesWhatANewOneWrites(ArchiveCompressionLevel level) {
        using var output = new MemoryStream();
        var encoder = new ArchiveDeflateEncoder(output, level);
        encoder.Finish();
        foreach (string shape in new[] { "mixed", "text", "empty", "one", "text", "random", "high" }) {
            byte[] input = Sample(shape);
            output.SetLength(0);
            encoder.Restart(output);
            encoder.Write(input, 0, input.Length);
            encoder.Finish();
            Assert.Equal(Encode(input, Math.Max(1, input.Length), level), output.ToArray());
        }
    }

    [Fact]
    public void SmallestSeparatesIncompressibleAndLowEntropyRegions() {
        byte[] input = SplitSample();
        byte[] balanced = Encode(input, input.Length);
        byte[] smallest = Encode(input, input.Length, ArchiveCompressionLevel.Smallest);

        Assert.True(smallest.Length + 100 < balanced.Length);
        Assert.True(OfficeDeflateStreamValidator.TryValidateExact(smallest, 0, smallest.Length, input.Length));
        using var decoded = new DeflateStream(new MemoryStream(smallest), CompressionMode.Decompress);
        using var output = new MemoryStream();
        decoded.CopyTo(output);
        Assert.Equal(input, output.ToArray());
    }

    [Theory]
    [InlineData("gzip")]
    [InlineData("tgz")]
    [InlineData("zip")]
    [InlineData("zip-descriptor")]
    [InlineData("cab")]
    public void WritersPassTheirLevelToDeflate(string container) {
        byte[] input = SplitSample();
        ArchiveWriteEntry[] entries = { ArchiveWriteEntry.File("input.bin", input) };
        Assert.True(Size(ArchiveCompressionLevel.Smallest) + 60 < Size(ArchiveCompressionLevel.Default));

        long Size(ArchiveCompressionLevel level) {
            using var output = new MemoryStream();
            switch (container) {
                case "gzip":
                    using (var source = new MemoryStream(input, writable: false))
                        GZipArchive.Compress(source, output, new() { CompressionLevel = level });
                    break;
                case "tgz":
                    TestArchives.Write(ArchiveFormat.TarGZip, output, entries, new() { CompressionLevel = level });
                    break;
                case "cab":
                    using (var writer = new CabArchiveWriter(output, new() { CompressionLevel = level }, leaveOpen: true))
                        writer.Add(ArchiveWriteEntry.File("input.bin", input));
                    break;
                default:
                    TestArchives.Write(ArchiveFormat.Zip, output, entries, new ZipArchiveWriterOptions {
                        CompressionLevel = level,
                        DataDescriptors = container == "zip-descriptor"
                    });
                    break;
            }
            return output.Length;
        }
    }

    private static byte[] SplitSample() {
        var input = new byte[8192];
        new Random(1234).NextBytes(input);
        for (int i = 4096; i < input.Length; i++) input[i] &= 31;
        return input;
    }

    internal static byte[] Encode(byte[] input, int chunk, ArchiveCompressionLevel level = ArchiveCompressionLevel.Default) {
        using var output = new MemoryStream();
        var encoder = new ArchiveDeflateEncoder(output, level);
        for (int offset = 0; offset < input.Length; offset += chunk) encoder.Write(input, offset, Math.Min(chunk, input.Length - offset));
        encoder.Finish();
        return output.ToArray();
    }

    internal static byte[] Sample(string shape) {
        var random = new Random(1234);
        switch (shape) {
            case "empty": return Array.Empty<byte>();
            case "one": return new byte[] { 42 };
            // Short input takes the fixed-code block, where bytes 144-255 use the nine-bit codes.
            case "high": return Encoding.UTF8.GetBytes("Zażółć gęślą jaźń.\n");
            case "text": return Encoding.UTF8.GetBytes(string.Concat(Enumerable.Range(0, 2000).Select(index => "Line " + index + ": zażółć gęślą jaźń.\n")));
            case "random": { var bytes = new byte[300_000]; random.NextBytes(bytes); return bytes; }
            case "runs": return Enumerable.Range(0, 400_000).Select(index => (byte)(index / 5000)).ToArray();
            default: {
                // Text, incompressible spans and long repeats across several 32 KiB windows and block boundaries.
                var output = new MemoryStream();
                for (int round = 0; round < 40; round++) {
                    byte[] text = Sample("text");
                    output.Write(text, 0, random.Next(1, text.Length));
                    var noise = new byte[random.Next(1, 40_000)]; random.NextBytes(noise); output.Write(noise, 0, noise.Length);
                    var zeros = new byte[random.Next(1, 70_000)]; output.Write(zeros, 0, zeros.Length);
                    for (int repeat = random.Next(300, 3000); repeat > 0; repeat--) output.WriteByte((byte)(repeat % 3));
                }
                return output.ToArray();
            }
        }
    }
}
