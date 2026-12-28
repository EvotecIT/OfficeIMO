using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>AVIF and HEIC pictures with HDR or wide-gamut CICP values are shown in sRGB, and the approximation is reported.</summary>
public sealed class DrawingHdrColorTests {
    // Expected values come from a separate calculation of BT.2100-3 Tables 4 and 5 and BT.2408-7 Annex 5.
    [Theory]
    [InlineData(16, new[] { 0, 200, 400, 520, 594, 769 }, new[] { 0, 27, 106, 186, 229, 255 })] // peak 999 cd/m2
    [InlineData(16, new[] { 0, 200, 400, 520, 593 }, new[] { 0, 27, 106, 186, 254 })] // peak below reference white: no roll-off
    [InlineData(18, new[] { 0, 200, 512, 767, 1023 }, new[] { 0, 45, 137, 229, 255 })]
    public void TenBitGrayFollowsThePublishedToneCurve(int transfer, int[] samples, int[] expected) {
        var plane = new ushort[64 * 64];
        for (int i = 0; i < samples.Length; i++) plane[i] = (ushort)samples[i];
        var frame = new OfficeAv1ReconstructedFrame(samples.Length, 1, 64, 64, 10, new[] { plane });
        var image = OfficeAvifColorConverter.Compose(frame, new OfficeAvifColorDescription(9, transfer, 9, true), null, new OfficeRasterDecodeOptions());
        for (int i = 0; i < samples.Length; i++) {
            OfficeColor pixel = image.GetPixel(i, 0);
            Assert.InRange(pixel.R, expected[i] - 1, expected[i] + 1);
            Assert.InRange(pixel.G, pixel.R - 1, pixel.R + 1);
            Assert.InRange(pixel.B, pixel.R - 1, pixel.R + 1);
        }
    }

    [Fact]
    public void ColorUnderFullTransparencyDoesNotDarkenTheVisiblePicture() {
        var plane = new ushort[64 * 64];
        plane[0] = 520; plane[1] = 1023; // The second pixel is PQ peak white.
        var opacity = new ushort[64 * 64];
        opacity[0] = 1023; opacity[1] = 1; // An alpha of 1 in 1023 rounds to fully transparent.
        var frame = new OfficeAv1ReconstructedFrame(2, 1, 64, 64, 10, new[] { plane });
        var alpha = new OfficeAv1ReconstructedFrame(2, 1, 64, 64, 10, new[] { opacity });
        var description = new OfficeAvifColorDescription(9, 16, 9, true);
        Assert.InRange(OfficeAvifColorConverter.Compose(frame, description, alpha, new OfficeRasterDecodeOptions()).GetPixel(0, 0).R, 185, 187);

        var decoded = OfficeRasterImage.FromOwnedRgba32(2, 1, new byte[] { 130, 130, 130, 255, 255, 255, 255, 0 });
        Assert.True(OfficeAvifColorConverter.ConvertRgbToSrgb(decoded, 9, 16, default));
        Assert.InRange(decoded.GetPixel(0, 0).R, 185, 191);
    }

    [Theory]
    [InlineData(1, 13, false, false)]
    [InlineData(1, 1, false, false)]
    [InlineData(2, 2, false, false)]
    [InlineData(5, 6, false, false)]
    [InlineData(12, 13, true, false)]
    [InlineData(9, 1, true, false)]
    [InlineData(9, 16, true, true)]
    [InlineData(9, 18, true, true)]
    public void AvifKeepsSdrPixelsAndConvertsWideGamutAndHdr(int primaries, int transfer, bool converted, bool toneMapped) {
        byte[] original = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "Avif", "avif-main10-420-full-alpha.avif"));
        Assert.True(OfficeRasterImageDecoder.TryDecode(original, new OfficeRasterDecodeOptions(), out var plain, out _));
        byte[] tagged = WithColor(original, primaries, transfer);
        Assert.True(OfficeRasterImageDecoder.TryDecode(tagged, new OfficeRasterDecodeOptions(), out var image, out var info));
        Assert.Equal(converted, !plain!.PixelBuffer.AsSpan().SequenceEqual(image!.PixelBuffer));
        for (int i = 3; i < plain.PixelBuffer.Length; i += 4) Assert.Equal(plain.PixelBuffer[i], image.PixelBuffer[i]);
        Assert.Equal(toneMapped ? OfficeRasterDecodeInfo.HdrToneMappedMessage : null, info.ColorNote);
        Assert.Equal(toneMapped, info.Diagnostic != null);
    }

    [Theory]
    [InlineData(16)]
    [InlineData(18)]
    public void HeicUsesTheSameToneMapping(int transfer) {
        byte[] colr = HeicTestFixture.Box("colr", HeicTestFixture.Join(Encoding.ASCII.GetBytes("nclx"),
            new byte[] { 0, 9, 0, (byte)transfer, 0, 9, 128 }));
        byte[] source = HeicTestFixture.Create(new[] { HeicTestFixture.Tile(0, 3, 2, colr) });
        var codec = new GrayCodec();
        Assert.True(OfficeRasterImageDecoder.TryDecode(source, new OfficeRasterDecodeOptions { ImageCodec = codec }, out var image, out var info), info.Diagnostic);
        Assert.NotNull(info.ColorNote);
        Assert.Equal(OfficeRasterDecodeInfo.HdrToneMappedMessage, info.Diagnostic);
        var plane = new ushort[64 * 64];
        for (int i = 0; i < 6; i++) plane[i / 3 * 64 + i % 3] = GrayCodec.Samples[i];
        var frame = new OfficeAv1ReconstructedFrame(3, 2, 64, 64, 8, new[] { plane });
        var avif = OfficeAvifColorConverter.Compose(frame, new OfficeAvifColorDescription(9, transfer, 9, true), null, new OfficeRasterDecodeOptions());
        Assert.Equal(avif.PixelBuffer, image!.PixelBuffer);
    }

    [Fact]
    public void EveryRenderedUseOfAnHdrPictureReportsTheApproximation() {
        byte[] hdr = WithColor(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", "Avif", "avif-main10-420-full.avif")), 9, 16);
        var scene = new OfficeDrawing(98, 33);
        scene.AddImage(hdr, "image/avif", new OfficeImageProjection(new OfficeImagePlacement(0, 0, 49, 33)));
        scene.AddImage(hdr, "image/avif", new OfficeImageProjection(new OfficeImagePlacement(49, 0, 49, 33)));
        var findings = new List<OfficeDiagnostic>();
        OfficeDrawingRasterRenderer.Render(scene, new OfficeDrawingRasterRenderOptions { DiagnosticSink = findings });
        Assert.Equal(2, findings.Count);
        Assert.All(findings, finding => {
            Assert.Equal("content-approximated", finding.Code);
            Assert.Equal(OfficeConversionLossKind.Approximation, finding.LossKind);
        });

        // SVG viewers cannot be given the AVIF, so its tone-mapped pixels are written as PNG.
        foreach (bool interpolate in new[] { true, false }) {
            var sink = new List<OfficeDiagnostic>();
            var single = new OfficeDrawing(49, 33);
            single.AddImage(hdr, "image/avif", new OfficeImageProjection(new OfficeImagePlacement(0, 0, 49, 33)),
                new OfficeDrawingImageOptions { Interpolate = interpolate });
            string svg = OfficeDrawingSvgExporter.ToSvg(single, 1D, OfficeSvgSizeUnit.Pixel, imageCodec: new OfficeRasterImageFallbackCodec(null, sink, "picture"));
            Assert.Contains("data:image/png", svg);
            Assert.Equal("content-approximated", Assert.Single(sink).Code);
        }

        OfficeRasterFrames frames = OfficeRasterFrames.Load(hdr);
        Assert.NotNull(frames.DecodeInfo.ColorNote);
        Assert.Equal(OfficeRasterDecodeInfo.HdrToneMappedMessage, frames.DecodeInfo.Diagnostic);
    }

    private static byte[] WithColor(byte[] source, int primaries, int transfer) {
        byte[] result = (byte[])source.Clone();
        int nclx = 0;
        while (result[nclx] != 'n' || result[nclx + 1] != 'c' || result[nclx + 2] != 'l' || result[nclx + 3] != 'x') nclx++;
        result[nclx + 5] = (byte)primaries;
        result[nclx + 7] = (byte)transfer;
        return result;
    }

    private sealed class GrayCodec : IOfficeRasterImageCodec {
        internal static readonly byte[] Samples = { 0, 50, 100, 130, 148, 192 };
        public bool TryDecode(byte[] bytes, string? contentType, out OfficeRasterImage? image) {
            image = new OfficeRasterImage(3, 2);
            for (int i = 0; i < Samples.Length; i++) image.SetPixel(i % 3, i / 3, OfficeColor.FromRgb(Samples[i], Samples[i], Samples[i]));
            return true;
        }
    }
}
