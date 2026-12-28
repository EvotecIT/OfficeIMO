using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Film grain synthesis against dav1d; the hashes cover every sample of the planes with the grain added.</summary>
public sealed class DrawingAvifFilmGrainTests {
    [Theory]
    [InlineData("grain-restricted")]
    [InlineData("grain-from-luma")]
    [InlineData("grain-422-twelve-bit")]
    public void GrainMatchesTheIndependentDecoder(string name) {
        byte[] bytes = File.ReadAllBytes(Asset(name + ".avif"));
        var options = new OfficeRasterDecodeOptions();
        Assert.True(OfficeAvifContainerReader.TryRead(bytes, options, out var container));
        Assert.True(OfficeAv1StillSequenceReader.TryRead(bytes, container!.Color, options, out var sequence));
        Assert.True(OfficeAv1StillFrameReader.TryRead(bytes, container.Color, sequence!, options, out var header));
        OfficeAv1ReconstructedFrame frame = OfficeAv1FrameReconstructor.Decode(bytes, sequence!, header!, options, OfficeAv1ReconstructionStage.Restored);
        OfficeRasterImage smooth = OfficeAvifColorConverter.Compose(frame, container.Color.ColorDescription ?? sequence!.Color, null, options);
        OfficeAv1FilmGrain.Apply(frame, header!.FilmGrain!, sequence!.Color.Matrix == 0, options);

        using var reference = JsonDocument.Parse(File.ReadAllText(Asset("grain-reference.json")));
        using var sha = SHA256.Create();
        Assert.Equal(reference.RootElement.GetProperty(name).GetString(), string.Concat(sha.ComputeHash(Samples(frame)).Select(value => value.ToString("x2"))));

        Assert.True(OfficeRasterImageDecoder.TryDecode(bytes, out var shown));
        Assert.NotEqual(smooth.PixelBuffer, shown!.PixelBuffer);
    }

    [Fact]
    public void ChromaScaledFromLumaWithoutPointsIsStillLimitedToTheRestrictedRange() {
        var frame = new OfficeAv1ReconstructedFrame(2, 2, 2, 2, 8, new[] { new ushort[] { 0, 255, 0, 255 }, new ushort[] { 0 }, new ushort[] { 255 } });
        OfficeAv1FilmGrain.Apply(frame, new OfficeAv1FilmGrain.Parameters { ChromaFromLuma = true, RestrictedRange = true, ScalingShift = 8 }, false, new OfficeRasterDecodeOptions());
        Assert.Equal(new byte[] { 0, 255, 0, 255, 16, 240 }, Samples(frame));
    }

    private static byte[] Samples(OfficeAv1ReconstructedFrame frame) {
        var result = new List<byte>();
        for (int plane = 0; plane < frame.PlaneCount; plane++) {
            int subX = plane == 0 ? 0 : frame.SubsamplingX, subY = plane == 0 ? 0 : frame.SubsamplingY;
            for (int y = 0; y < (frame.Height + subY) >> subY; y++) {
                for (int x = 0; x < (frame.Width + subX) >> subX; x++) {
                    int value = frame.Value(plane, x, y);
                    result.Add((byte)value);
                    if (frame.BitDepth > 8) result.Add((byte)(value >> 8));
                }
            }
        }
        return result.ToArray();
    }

    private static string Asset(string name) => Path.Combine(AppContext.BaseDirectory, "TestAssets", "Avif", name);
}
