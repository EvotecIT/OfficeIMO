using System.Diagnostics;
using System.Text;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchivePartEncodingTests {
    private const int PartSize = 64 * 1024;

    [Theory]
    [InlineData(ArchiveCompression.Xz, ArchiveCompressionLevel.Fastest)]
    [InlineData(ArchiveCompression.Xz, ArchiveCompressionLevel.Default)]
    [InlineData(ArchiveCompression.Zstandard, ArchiveCompressionLevel.Fastest)]
    [InlineData(ArchiveCompression.Zstandard, ArchiveCompressionLevel.Default)]
    [InlineData(ArchiveCompression.Zstandard, ArchiveCompressionLevel.Smallest)]
    public void PartsGiveTheSameBytesForEveryThreadCountAndDecodeBack(ArchiveCompression method, ArchiveCompressionLevel level) {
        byte[] input = Input();
        byte[] single = Compress(input, method, new() { CompressionLevel = level, PartSize = PartSize });

        // Four threads, written in odd-sized pieces through the stream API.
        using var threaded = new MemoryStream();
        using (Stream writer = ArchiveCodec.CreateCompressionStream(threaded, method,
                   new() { CompressionLevel = level, PartSize = PartSize, MaxDegreeOfParallelism = 4, LeaveOpen = true })) {
            for (int offset = 0; offset < input.Length; offset += 4099)
                writer.Write(input, offset, Math.Min(4099, input.Length - offset));
        }

        Assert.Equal(single, threaded.ToArray());
        Assert.NotEqual(Compress(input, method, new() { CompressionLevel = level }), single);
        using var decoded = new MemoryStream();
        ArchiveCodec.Decompress(new MemoryStream(single), decoded, new() { Method = method });
        Assert.Equal(input, decoded.ToArray());
    }

    [Theory]
    [InlineData(nameof(ArchiveFormat.TarXz))]
    [InlineData(nameof(ArchiveFormat.TarZstandard))]
    public void CompressedTarsSplitIntoPartsWithTheSameBytesOnEveryThreadCount(string formatName) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        byte[] content = Input();
        byte[] Write(int threads) {
            using var archive = new MemoryStream();
            TestArchives.Write(format, archive, [ArchiveWriteEntry.File("data.bin", content)],
                new ArchiveWriterOptions { PartSize = PartSize, MaxDegreeOfParallelism = threads });
            return archive.ToArray();
        }

        byte[] archive = Write(1);
        Assert.Equal(archive, Write(3));
        Assert.Equal(content, Assert.Single(ArchiveFormatReader.ReadTar(archive)).Data);
    }

    [Theory]
    [InlineData(ArchiveCompression.Xz)]
    [InlineData(ArchiveCompression.Zstandard)]
    public void ZipMembersSplitIntoPartsWithTheSameBytesOnEveryThreadCount(ArchiveCompression method) {
        byte[] content = Input();
        byte[] Write(int threads) {
            using var archive = new MemoryStream();
            TestArchives.Write(ArchiveFormat.Zip, archive, [ArchiveWriteEntry.File("data.bin", content)],
                new ZipArchiveWriterOptions { Compression = method, PartSize = PartSize, MaxDegreeOfParallelism = threads });
            return archive.ToArray();
        }

        byte[] zip = Write(1);
        Assert.Equal(zip, Write(4));
        (_, IReadOnlyList<ArchiveMemberData> members) = ArchiveFormatReader.ReadZipSevenZipOrRar(
            new MemoryStream(zip), new ArchiveMemberReadOptions(), default);
        Assert.Equal(content, Assert.Single(members).Data);
    }

    [Fact]
    public void ZstandardPartsDeclareAWindowNoLargerThanAPart() {
        // 96 KiB is not a power of two, so the window has to drop to 64 KiB for a reader limited to the part size.
        const int part = 96 * 1024;
        byte[] input = Input();
        byte[] encoded = Compress(input, ArchiveCompression.Zstandard, new() { PartSize = part });
        using var decoded = new MemoryStream();
        ArchiveCodec.Decompress(new MemoryStream(encoded), decoded,
            new() { Method = ArchiveCompression.Zstandard, MaxWindowBytes = part });
        Assert.Equal(input, decoded.ToArray());
    }

    [Fact]
    public void PartSizeAndParallelismAreChecked() {
        var options = new ArchiveCompressionOptions();
        Assert.Throws<ArgumentOutOfRangeException>(() => options.PartSize = 64 * 1024 - 1);
        Assert.Throws<ArgumentOutOfRangeException>(() => options.MaxDegreeOfParallelism = 0);
        Assert.Throws<ArgumentOutOfRangeException>(() => new ArchiveWriterOptions { PartSize = (1 << 30) + 1 }.Validate());
    }

#if NET5_0_OR_GREATER
    [PartToolInteropFact]
    public void XzAndZstdReadEveryPart() {
        byte[] input = Input();
        using var fixture = new ArchiveFixtures();
        string xz = Path.Combine(fixture.Root, "parts.xz");
        string zst = Path.Combine(fixture.Root, "parts.zst");
        var options = new ArchiveCompressionOptions { PartSize = PartSize, MaxDegreeOfParallelism = 4 };
        File.WriteAllBytes(xz, Compress(input, ArchiveCompression.Xz, options));
        File.WriteAllBytes(zst, Compress(input, ArchiveCompression.Zstandard, options));

        // xz lists one block per part, each recording both sizes, which lets xz decode the blocks on several threads,
        // and declaring a dictionary no larger than the part.
        string listing = Run("xz", "--robot", "--list", "-vv", xz);
        string[] blocks = listing.Split('\n').Where(line => line.StartsWith("block\t", StringComparison.Ordinal)).ToArray();
        Assert.Equal((input.Length + PartSize - 1) / PartSize, blocks.Length);
        Assert.All(blocks, block => Assert.Equal("cu", block.Split('\t')[12]));
        Assert.EndsWith("dict=64KiB", blocks[0], StringComparison.Ordinal);
        Assert.EndsWith("dict=32KiB", blocks[^1], StringComparison.Ordinal);
        Run("xz", "-t", "-T4", xz);
        Run("zstd", "-q", "-t", zst);
        string decoded = Path.Combine(fixture.Root, "parts.out");
        Run("zstd", "-q", "-d", "-o", decoded, zst);
        Assert.Equal(input, File.ReadAllBytes(decoded));
    }

    private static string Run(string tool, params string[] arguments) {
        var start = new ProcessStartInfo(tool) { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false };
        foreach (string argument in arguments) start.ArgumentList.Add(argument);
        using Process process = Process.Start(start)!;
        string output = process.StandardOutput.ReadToEnd();
        string error = process.StandardError.ReadToEnd();
        process.WaitForExit();
        Assert.True(process.ExitCode == 0, tool + " failed (" + process.ExitCode + "): " + error + output);
        return output;
    }

    private sealed class PartToolInteropFactAttribute : FactAttribute {
        public PartToolInteropFactAttribute() {
            if (Environment.GetEnvironmentVariable("OFFICEIMO_RUN_ARCHIVE_TOOL_INTEROP") != "1")
                Skip = "Set OFFICEIMO_RUN_ARCHIVE_TOOL_INTEROP=1 to check the parts with xz and zstd.";
        }
    }
#endif

    private static byte[] Compress(byte[] input, ArchiveCompression method, ArchiveCompressionOptions options) {
        using var output = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(input, writable: false), output, method, options);
        return output.ToArray();
    }

    /// <summary>Five and a half parts of text whose phrases recur across part boundaries, with byte runs and short
    /// periods at each part's start, where an encoder that carried repeat offsets into a new part would code them.</summary>
    private static byte[] Input() {
        var text = new StringBuilder();
        string[] words = { "archive", "part", "block", "window", "thread", "offset", "match", "literal" };
        uint state = 0x2545f491;
        while (text.Length < 5 * PartSize + PartSize / 2) {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            text.Append(words[state % words.Length]).Append(state % 7 == 0 ? ".\n" : " ");
        }
        byte[] input = Encoding.ASCII.GetBytes(text.ToString());
        for (int part = 1; part * PartSize < input.Length; part++) {
            int start = part * PartSize;
            for (int index = 0; index < 64; index++) input[start + index] = (byte)'a';
            for (int index = 64; index < 160; index++) input[start + index] = (byte)"abcd"[index % 4];
        }
        return input;
    }
}
