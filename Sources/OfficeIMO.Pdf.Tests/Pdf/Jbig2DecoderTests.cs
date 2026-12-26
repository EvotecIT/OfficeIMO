using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Pdf.Filters;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>
/// JBIG2 decoding (ITU-T T.88) of independently encoded streams against the encoder's source image or jbig2dec.
/// See Sources/OfficeIMO.TestAssets/Images/Jbig2/PROVENANCE.md.
/// </summary>
public sealed class Jbig2DecoderTests {
    private static readonly string Folder = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Images", "Jbig2");

    public static TheoryData<string> Fixtures() {
        var data = new TheoryData<string>();
        foreach (JsonElement entry in ReadManifest().GetProperty("files").EnumerateArray()) data.Add(entry.GetProperty("file").GetString()!);
        return data;
    }

    [Theory]
    [MemberData(nameof(Fixtures))]
    public void DecodesFixtureLikeTheReference(string file) {
        JsonElement entry = ReadManifest().GetProperty("files").EnumerateArray().Single(item => item.GetProperty("file").GetString() == file);
        byte[] bytes = File.ReadAllBytes(Path.Combine(Folder, file));
        Assert.Equal(entry.GetProperty("sha256").GetString(), Sha256(bytes));
        int width = entry.GetProperty("width").GetInt32(), height = entry.GetProperty("height").GetInt32();

        byte[] rows = Jbig2Decoder.Decode(Jbig2EmbeddedStream.FromFile(bytes), null, width, height, 64 * 1024 * 1024, CancellationToken.None);
        for (int index = 0; index < rows.Length; index++) rows[index] = (byte)~rows[index];
        ClearPadding(rows, width, height);
        Assert.Equal(entry.GetProperty("rowsSha256").GetString(), Sha256(rows));
        Assert.Null(Jbig2Decoder.FindUnsupportedFeature(Jbig2EmbeddedStream.FromFile(bytes)));
    }

    // Untrusted input: truncated and corrupted streams must fail with InvalidDataException or decode within budget.
    [Theory]
    [InlineData("bitmap-symbol-symhuffrefine-textrefine.jbig2")]
    [InlineData("bitmap-halftone-10bpp-mmr.jbig2")]
    [InlineData("bitmap-symbol-texthuffrefinecustom.jbig2")]
    [InlineData("bitmap-refine-template1-tpgron.jbig2")]
    public void MalformedInputFailsClosed(string file) {
        byte[] original = Jbig2EmbeddedStream.FromFile(File.ReadAllBytes(Path.Combine(Folder, file)));
        var random = new Random(file.Length);
        for (int round = 0; round < 400; round++) {
            byte[] mutated = round < 100 ? original.Take(original.Length * round / 100).ToArray() : (byte[])original.Clone();
            if (round >= 100) {
                for (int change = 0; change <= random.Next(6); change++) mutated[random.Next(mutated.Length)] = (byte)random.Next(256);
            }
            try {
                Jbig2Decoder.Decode(mutated, null, 399, 400, 4 * 1024 * 1024, CancellationToken.None);
            } catch (InvalidDataException) {
            } catch (NotSupportedException) {
            }
        }
    }

    [Fact]
    public void SmallImageCannotUseTheWorkOfALargeOne() {
        // Each generic region covers 4 megapixels on a 16-pixel page and takes a few bytes to describe.
        var stream = new List<byte> { 0, 0, 0, 0, 48, 0, 1, 0, 0, 0, 19, 0, 0, 0, 16, 0, 0, 0, 16, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 };
        for (byte number = 1; number <= 4; number++) {
            stream.AddRange(new byte[] { 0, 0, 0, number, 38, 0, 1, 0, 0, 0, 28 });
            stream.AddRange(new byte[] { 0, 0, 8, 0, 0, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 });
            stream.AddRange(new byte[] { 3, 0xFF, 0xFD, 0xFF, 2, 0xFE, 0xFE, 0xFE, 0, 0 });
        }
        byte[] data = stream.ToArray();
        var exception = Assert.Throws<InvalidDataException>(() => Jbig2Decoder.Decode(data, null, 16, 16, 64 * 1024 * 1024, CancellationToken.None));
        Assert.Contains("work budget", exception.Message, StringComparison.Ordinal);
        // The same regions are layers of a full page.
        Assert.NotEmpty(Jbig2Decoder.Decode(data, null, 2048, 2048, 64 * 1024 * 1024, CancellationToken.None));
    }

    [Fact]
    public void DecodingObservesCancellation() {
        byte[] embedded = Jbig2EmbeddedStream.FromFile(File.ReadAllBytes(Path.Combine(Folder, "bitmap-halftone.jbig2")));
        Assert.ThrowsAny<OperationCanceledException>(() =>
            Jbig2Decoder.Decode(embedded, null, 399, 400, 64 * 1024 * 1024, new CancellationToken(true)));
    }

    private static void ClearPadding(byte[] rows, int width, int height) {
        int stride = (width + 7) / 8, bits = width & 7;
        if (bits == 0) return;
        for (int y = 0; y < height; y++) rows[y * stride + stride - 1] &= (byte)(0xFF << (8 - bits));
    }

    private static string Sha256(byte[] data) {
        using var hash = SHA256.Create();
        return BitConverter.ToString(hash.ComputeHash(data)).Replace("-", string.Empty).ToLowerInvariant();
    }

    private static JsonElement ReadManifest() =>
        JsonDocument.Parse(File.ReadAllText(Path.Combine(Folder, "manifest.json"))).RootElement;
}
