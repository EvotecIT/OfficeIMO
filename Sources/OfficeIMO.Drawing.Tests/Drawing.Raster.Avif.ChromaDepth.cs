using System.IO.Compression;
using System.Text.Json;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>4:4:4, 4:2:2, RGB and twelve-bit pictures must decode to the samples of dav1d and libaom.</summary>
public sealed class DrawingAvifChromaDepthTests {
    [Theory]
    [InlineData("444-8-alpha")]
    [InlineData("444-10-screen")]
    [InlineData("444-12-alpha")]
    [InlineData("444-12-superres")]
    [InlineData("422-8")]
    [InlineData("422-12-screen")]
    [InlineData("420-12-alpha")]
    [InlineData("rgb-12-lossless")]
    [InlineData("gray-12")]
    public void EveryPlaneMatchesTheIndependentDecoders(string name) {
        using var file = File.OpenRead(Asset("chroma-depth-reference.json.gz"));
        using var gzip = new GZipStream(file, CompressionMode.Decompress);
        using var reference = JsonDocument.Parse(gzip);
        JsonElement expected = reference.RootElement.GetProperty(name);
        byte[] bytes = Read(name);
        var options = new OfficeRasterDecodeOptions();
        Assert.True(OfficeAvifContainerReader.TryRead(bytes, options, out var container));
        var items = container!.Alpha == null ? new[] { container.Color } : new[] { container.Color, container.Alpha };
        Assert.Equal(expected.GetArrayLength(), items.Length);
        for (int item = 0; item < items.Length; item++) {
            Assert.True(OfficeAv1StillSequenceReader.TryRead(bytes, items[item], options, out var sequence));
            Assert.True(OfficeAv1StillFrameReader.TryRead(bytes, items[item], sequence!, options, out var frame));
            var decoded = OfficeAv1FrameReconstructor.Decode(bytes, sequence!, frame!, options, OfficeAv1ReconstructionStage.Restored);
            Assert.Equal(expected[item].GetArrayLength(), decoded.PlaneCount);
            for (int plane = 0; plane < decoded.PlaneCount; plane++) {
                int subX = plane == 0 ? 0 : decoded.SubsamplingX, subY = plane == 0 ? 0 : decoded.SubsamplingY;
                int width = (decoded.Width + subX) >> subX, height = (decoded.Height + subY) >> subY;
                byte[] samples = expected[item][plane].GetBytesFromBase64();
                Assert.Equal(width * height * 2, samples.Length);
                for (int i = 0; i < width * height; i++) {
                    int sample = samples[2 * i] | samples[2 * i + 1] << 8;
                    Assert.True(sample == decoded.Value(plane, i % width, i / width),
                        $"{name}, item {item}, plane {plane} ({i % width},{i / width}): expected {sample}, decoded {decoded.Value(plane, i % width, i / width)}");
                }
            }
        }
    }

    [Fact]
    public void RgbPlanesKeepTheirTwelveBitsAsSixteenBitSamples() {
        byte[] bytes = Read("rgb-12-lossless");
        var deep = new OfficeDeepSamples { Keep = true };
        Assert.True(OfficeAvifCodec.TryDecode(bytes, new OfficeRasterDecodeOptions { DeepSamples = deep }, out var image));
        Assert.Equal(12, deep.SourceBits);
        // The drawing has a disc of 90 % red, 10 % green and 20 % blue around (27, 12); lossless RGB stores it exactly.
        int pixel = (12 * 45 + 27) * 4;
        Assert.Equal(new ushort[] { Scale(3686), Scale(410), Scale(819), 65535 }, deep.Rgba!.Skip(pixel).Take(4));
        Assert.Equal(new byte[] { 230, 26, 51, 255 }, image!.GetPixels().Skip(pixel).Take(4));

        static ushort Scale(int sample) => (ushort)Math.Floor(sample * 65535.0 / 4095 + .5);
    }

    [Theory]
    [InlineData(0, 0, 1)]
    [InlineData(1, 0, 2)]
    public void ChromaCoversOnlyThePixelsItsLayoutGivesIt(int subX, int subY, int columns) {
        const int stride = 64;
        int chromaStride = stride >> subX;
        ushort[][] planes = { new ushort[stride * 64], new ushort[chromaStride * (64 >> subY)], new ushort[chromaStride * (64 >> subY)] };
        for (int i = 0; i < planes[0].Length; i++) planes[0][i] = 128;
        for (int i = 0; i < planes[1].Length; i++) planes[1][i] = planes[2][i] = 128;
        planes[2][chromaStride] = 200; // First chroma sample of the second row.
        var frame = new OfficeAv1ReconstructedFrame(columns, 3, stride, 64, 8, planes, subX, subY);
        byte[] pixels = OfficeAvifColorConverter.Compose(frame, new OfficeAvifColorDescription(1, 13, 1, true), null,
            new OfficeRasterDecodeOptions()).GetPixels();
        for (int y = 0; y < 3; y++)
            for (int x = 0; x < columns; x++)
                Assert.Equal(y == 1 ? 241 : 128, pixels[(y * columns + x) * 4]); // 128 + 1.5748 * 72
    }

    [Theory]
    [InlineData("444-12-alpha")]
    [InlineData("422-12-screen")]
    [InlineData("420-12-alpha")]
    public void ContradictoryOrDamagedFilesAreRefused(string name) {
        byte[] original = Read(name);
        int configuration = original.AsSpan().IndexOf("av1C"u8) + 4;
        foreach (byte bit in new byte[] { 0x04, 0x08, 0x20, 0x40 }) { // Chroma halvings, twelve bits, high depth.
            byte[] contradictory = (byte[])original.Clone();
            contradictory[configuration + 2] ^= bit;
            Assert.False(OfficeRasterImageDecoder.TryDecode(contradictory, out _));
        }
        for (int length = 0; length < original.Length; length += 97)
            Assert.False(OfficeRasterImageDecoder.TryDecode(original.AsSpan(0, length).ToArray(), out _));
    }

    private static byte[] Read(string name) => File.ReadAllBytes(Asset("avif-" + name + ".avif"));
    private static string Asset(string name) => Path.Combine(AppContext.BaseDirectory, "TestAssets", "Avif", name);
}
