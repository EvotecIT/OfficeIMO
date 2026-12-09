using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class LzipArchiveWriterTests {
    [Fact]
    public void EmptyInputIsOneMemberWithOnlyTheEndMarker() {
        using var packed = new MemoryStream();
        LzipArchive.Compress(new MemoryStream(), packed, ArchiveCompressionLevel.Fastest);

        byte[] wire = packed.ToArray();
        Assert.Equal(new byte[] { (byte)'L', (byte)'Z', (byte)'I', (byte)'P', 1, 16 }, wire.Take(6).ToArray());
        Assert.Equal((ulong)wire.Length, BitConverter.ToUInt64(wire, wire.Length - 8));
        packed.Position = 0;
        LzipReadResult result = LzipArchive.Decompress(packed, Stream.Null);
        Assert.Equal((1, 0L), (result.MemberCount, result.Length));
    }

    [Theory]
    [InlineData(ArchiveCompressionLevel.Fastest)]
    [InlineData(ArchiveCompressionLevel.Fast)]
    [InlineData(ArchiveCompressionLevel.Default)]
    [InlineData(ArchiveCompressionLevel.Best)]
    [InlineData(ArchiveCompressionLevel.Smallest)]
    public void EveryLevelRoundTripsAndIgnoresTheWritePattern(ArchiveCompressionLevel level) {
        byte[] plain = Input();
        using var whole = new MemoryStream();
        LzipArchive.Compress(new MemoryStream(plain), whole, level);
        using var pieces = new MemoryStream();
        using (Stream writer = LzipArchive.CreateWriter(pieces, level, leaveOpen: true)) {
            for (int offset = 0; offset < plain.Length; offset += 4099) {
                writer.Write(plain, offset, Math.Min(4099, plain.Length - offset));
                writer.Flush();
            }
        }

        Assert.Equal(whole.ToArray(), pieces.ToArray());
        whole.Position = 0;
        using var restored = new MemoryStream();
        LzipArchive.Decompress(whole, restored);
        Assert.Equal(plain, restored.ToArray());
    }

    [Fact]
    public void LzipOutputIsPinned() {
        // Guards determinism across platforms, target frameworks and releases; the reference lzip reads these bytes.
        using var packed = new MemoryStream();
        LzipArchive.Compress(new MemoryStream(Input()), packed, ArchiveCompressionLevel.Default);

        using var sha = SHA256.Create();
        Assert.Equal("F7D51F95BB338AE04537BDBE3233B56766B923E84E9A66C697B95283C34FD22D", BitConverter.ToString(sha.ComputeHash(packed.ToArray())).Replace("-", ""));
    }

    [Fact]
    public void TarWriterWrapsTheArchiveInLzip() {
        ArchiveWriteEntry[] entries = { ArchiveWriteEntry.File("data.bin", Input(), new DateTimeOffset(2020, 1, 1, 0, 0, 0, TimeSpan.Zero)) };
        using var packed = new MemoryStream();
        TarArchiveWriter.Create(packed, entries, new TarArchiveWriterOptions { Compression = ArchiveCompression.Lzip });

        packed.Position = 0;
        Assert.Equal(ArchiveFormat.Lzip, ArchiveInspector.Detect(packed));
        using ArchiveInspection inspection = ArchiveInspector.Open(packed);
        Assert.Equal(ArchiveFormat.TarLzip, inspection.Format);
        Assert.Equal(Input(), inspection.ReadFiles().Single().Data.ToArray());
    }

    internal static byte[] Input() {
        // Text with long repeats, a run and an incompressible tail, so matches, literals and both length coders are used.
        var output = new MemoryStream();
        byte[] line = Encoding.ASCII.GetBytes("The lzip writer keeps the same bytes for the same input. ");
        for (int index = 0; index < 3000; index++) output.Write(line, 0, line.Length - (index % 7));
        output.Write(new byte[5000], 0, 5000);
        var random = new byte[20_000];
        new Random(7).NextBytes(random);
        output.Write(random, 0, random.Length);
        return output.ToArray();
    }
}
