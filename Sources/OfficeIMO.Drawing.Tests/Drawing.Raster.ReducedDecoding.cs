using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingRasterReducedDecodingTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ReducedDecode_AveragesWholeBlocksOfTheSource(bool png) {
        const int width = 64, height = 48;
        var source = new OfficeRasterImage(width, height, OfficeColor.White);
        for (int y = 0; y < height; y++) for (int x = 0; x < width / 2; x++) source.SetPixel(x, y, OfficeColor.Black);
        byte[] bytes = png ? OfficePngWriter.Encode(source) : OfficeJpegWriter.WriteRgba(width, height, source.GetPixels(), width * 4, 100);

        Assert.True(OfficeRasterReducedDecoder.TryIdentify(bytes, out OfficeImageFormat format, out int readWidth, out int readHeight));
        Assert.Equal((width, height), (readWidth, readHeight));
        Assert.True(OfficeRasterReducedDecoder.TryDecode(bytes, format, 8, CancellationToken.None, out OfficeRasterImage? reduced));
        Assert.Equal((width / 8, height / 8), (reduced!.Width, reduced.Height));
        Assert.InRange(reduced.GetPixel(1, 3).R, 0, 4);
        Assert.InRange(reduced.GetPixel(6, 3).R, 251, 255);
    }

    // The averages of the converted colors differ from the converted averages wherever neighbouring pixels do.
    [Theory]
    [InlineData("png", "icc-dci-p3-matrix.icc")]
    [InlineData("png", "icc-rgb-lut-v4.icc")]
    [InlineData("jpeg", "icc-dci-p3-matrix.icc")]
    [InlineData("rgb-jpeg", "icc-dci-p3-matrix.icc")]
    [InlineData("cmyk", "littlecms-cmyk-lut.icc")]
    [InlineData("ycck", "littlecms-cmyk-lut.icc")]
    public void ReducedDecode_AveragesTheColorsOfTheProfile(string kind, string profileName) {
        string assets = Path.Combine(AppContext.BaseDirectory, "TestAssets");
        byte[] encoded;
        if (kind is "cmyk" or "ycck") {
            encoded = File.ReadAllBytes(Path.Combine(assets, "JpegArithmeticColor", kind == "cmyk" ? "b8-c0-p0-s0-a0-q90.jpg" : "b8-c1-p0-s0-a0-q90.jpg"));
        } else {
            var picture = new OfficeRasterImage(35, 19, OfficeColor.White);
            for (int y = 0; y < 19; y++) for (int x = 0; x < 35; x++)
                picture.SetPixel(x, y, (x + y) % 2 == 0 ? OfficeColor.FromRgb(250, (byte)(y * 10), 20) : OfficeColor.FromRgb((byte)(x * 5), 200, 240));
            encoded = picture.ToBytes(kind == "png" ? OfficeImageExportFormat.Png : OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions {
                Jpeg = new OfficeJpegEncodeOptions { Quality = 95, Subsampling = kind == "jpeg" ? OfficeJpegSubsampling.Y420 : OfficeJpegSubsampling.Y444 }
            });
            if (kind == "rgb-jpeg") encoded = AsPlainRgb(encoded);
        }
        byte[] tagged = OfficeImageMetadata.Apply(encoded, new OfficeImageMetadata {
            IccProfile = File.ReadAllBytes(Path.Combine(assets, "IccColorCorpus", profileName))
        });
        Assert.True(OfficeRasterImageDecoder.TryDecode(tagged, null, out OfficeRasterImage? full, out OfficeRasterDecodeInfo info));
        Assert.Null(info.ColorNote);
        Assert.True(OfficeRasterReducedDecoder.TryIdentify(tagged, out OfficeImageFormat format, out int width, out int height));

        Assert.True(OfficeRasterReducedDecoder.TryDecodeToSrgb(tagged, format, width, height, 2, CancellationToken.None,
            out OfficeRasterImage? reduced, out string? colorNote));

        Assert.Null(colorNote);
        Assert.Equal(((width + 1) / 2, (height + 1) / 2), (reduced!.Width, reduced.Height));
        for (int y = 0; y < reduced.Height; y++) for (int x = 0; x < reduced.Width; x++) {
            int red = 0, green = 0, blue = 0, count = 0;
            for (int row = y * 2; row < Math.Min(height, y * 2 + 2); row++) for (int column = x * 2; column < Math.Min(width, x * 2 + 2); column++, count++) {
                OfficeColor source = full!.GetPixel(column, row);
                red += source.R; green += source.G; blue += source.B;
            }
            OfficeColor actual = reduced.GetPixel(x, y);
            Assert.InRange(Math.Abs(actual.R - red / (double)count), 0D, 1D);
            Assert.InRange(Math.Abs(actual.G - green / (double)count), 0D, 1D);
            Assert.InRange(Math.Abs(actual.B - blue / (double)count), 0D, 1D);
            Assert.Equal(255, actual.A);
        }

        // Marks the samples as RGB with an Adobe segment and numbers the components backwards, so only their order tells the channels.
        static byte[] AsPlainRgb(byte[] jpeg) {
            byte[] bytes = (byte[])jpeg.Clone();
            for (int offset = 2; ; offset += 2 + (bytes[offset + 2] << 8 | bytes[offset + 3])) {
                int first = bytes[offset + 1] == 0xC0 ? offset + 10 : bytes[offset + 1] == 0xDA ? offset + 5 : 0;
                int step = bytes[offset + 1] == 0xC0 ? 3 : 2;
                for (int index = 0; first > 0 && index < 3; index++) bytes[first + index * step] = (byte)(3 - index);
                if (bytes[offset + 1] == 0xDA) break;
            }
            byte[] adobe = { 0xFF, 0xEE, 0, 14, (byte)'A', (byte)'d', (byte)'o', (byte)'b', (byte)'e', 0, 100, 0, 0, 0, 0, 0 };
            return bytes.Take(2).Concat(adobe).Concat(bytes.Skip(2)).ToArray();
        }
    }

    [Theory]
    [InlineData(400_000_000, 1, 0L, 0)]
    [InlineData(400_000_000, 1, 1L, 400_000_000)]
    [InlineData(9000, 9000, 1_000_000L, 9)]
    public void ChooseReduction_FindsTheSmallestThatFits(int width, int height, long maximumPixels, int expected) =>
        Assert.Equal(expected, OfficeRasterReducedDecoder.ChooseReduction(OfficeImageFormat.Png, width, height, 9000, 9000, maximumPixels));

    [Fact]
    public void ReducedDecode_RejectsDamagedPngContainers() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(16, 16, OfficeColor.Red));
        Assert.True(OfficeRasterReducedDecoder.TryDecode(png, OfficeImageFormat.Png, 2, CancellationToken.None, out _));

        // The last chunk is an empty IEND of 12 bytes, so the CRC of the image data ends right before it.
        byte[] wrongCrc = (byte[])png.Clone();
        wrongCrc[png.Length - 13] ^= 1;
        Assert.False(OfficeRasterReducedDecoder.TryDecode(wrongCrc, OfficeImageFormat.Png, 2, CancellationToken.None, out _));
        Assert.False(OfficeRasterReducedDecoder.TryDecode(png.Take(png.Length - 12).ToArray(), OfficeImageFormat.Png, 2, CancellationToken.None, out _));
    }

    [Fact]
    public void ImageOverThePixelLimit_IsDrawnAtReducedDetail() {
        const int side = 7200;
        // One-bit rows of zeros under a palette whose first entry is red.
        byte[] png = OfficePngWriter.EncodeStoredScanlines(side, side, 1, 3, new byte[] { 255, 0, 0 }, static (_, _) => { });
        Assert.True((long)side * side > OfficeRasterGuards.MaxPixels);
        var drawing = new OfficeDrawing(40, 40);
        drawing.AddImage(png, "image/png", new OfficeImageProjection(new OfficeImagePlacement(0, 0, 40, 40)));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(20, 20));
    }

    [Theory]
    [InlineData(1D, false)]
    [InlineData(0.5D, false)]
    [InlineData(0.5D, true)]
    public void ManyImagesOverThePixelLimit_LeaveRoomForLaterContent(double opacity, bool tiled) {
        const int side = 7200;
        byte[] png = OfficePngWriter.EncodeStoredScanlines(side, side, 1, 3, new byte[] { 255, 0, 0 }, static (_, _) => { });
        var drawing = new OfficeDrawing(2200, 2200);
        for (int index = 0; index < 4; index++) {
            OfficeDrawing target = tiled ? new OfficeDrawing(2200, 2200) : drawing;
            target.AddImage(png, "image/png", new OfficeImageProjection(new OfficeImagePlacement(0, 0, 2200, 2200)),
                new OfficeDrawingImageOptions { Opacity = opacity });
            if (tiled) drawing.AddTilingPattern(target, new OfficeImagePlacement(0, 0, 2200, 2200), 2200, 2200);
        }
        var later = new OfficeDrawing(2200, 2200);
        OfficeShape shape = OfficeShape.Rectangle(2200, 2200);
        shape.FillColor = OfficeColor.Blue;
        later.AddShape(shape, 0, 0);
        drawing.AddEffectDrawing(later, OfficeTransform.Identity, opacity: 0.5D);

        var diagnostics = new List<OfficeDiagnostic>();
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            Background = OfficeColor.White, DiagnosticSink = diagnostics
        });
        Assert.InRange(raster.GetPixel(1100, 1100).B, 127, 143);
        Assert.Empty(diagnostics);
    }

    [Fact]
    public void RepeatedImageOverThePixelLimit_IsDrawnInEveryTile() {
        const int side = 7200;
        byte[] png = OfficePngWriter.EncodeStoredScanlines(side, side, 1, 3, new byte[] { 255, 0, 0 }, static (_, _) => { });
        var drawing = new OfficeDrawing(4400, 2200);
        drawing.AddImagePattern(png, "image/png", new OfficeImagePatternLayout(
            new OfficeImagePlacement(0, 0, 4400, 2200), new OfficeImagePlacement(0, 0, 2200, 2200)));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions { Background = OfficeColor.White });
        Assert.Equal(OfficeColor.Red, raster.GetPixel(1100, 1100));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(3300, 1100));
    }

    [Theory]
    [InlineData(3600, 6, 1D)]
    [InlineData(6000, 2, .5D)]
    public void SeveralPhotosOnOnePage_AreAllDrawn(int side, int count, double opacity) {
        byte[] png = OfficePngWriter.EncodeStoredScanlines(side, side, 1, 3, new byte[] { 255, 0, 0 }, static (_, _) => { });
        var drawing = new OfficeDrawing(count * 100, 100);
        for (int index = 0; index < count; index++) {
            drawing.AddImage(png, "image/png", new OfficeImageProjection(new OfficeImagePlacement(index * 100, 0, 100, 100)),
                new OfficeDrawingImageOptions { Opacity = opacity });
        }
        var diagnostics = new List<OfficeDiagnostic>();

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            Background = OfficeColor.White, DiagnosticSink = diagnostics
        });
        for (int index = 0; index < count; index++) {
            OfficeColor pixel = raster.GetPixel(index * 100 + 50, 50);
            Assert.Equal(255, pixel.R);
            Assert.InRange(pixel.G, opacity < 1D ? 126 : 0, opacity < 1D ? 129 : 0);
        }
        Assert.Empty(diagnostics);
    }

    // Neither needs a smoothed copy, so the whole picture fits.
    [Theory]
    [InlineData(5000, true)]
    [InlineData(4998, false)]
    public void PhotoDrawnWithoutSmoothing_KeepsItsDetail(int size, bool interpolate) {
        const int side = 5000;
        byte[] png = OfficePngWriter.EncodeStoredScanlines(side, side, 1, 3, new byte[] { 255, 0, 0 }, static (_, _) => { });
        var drawing = new OfficeDrawing(size, size);
        drawing.AddImage(png, "image/png", new OfficeImageProjection(new OfficeImagePlacement(0, 0, size, size)),
            new OfficeDrawingImageOptions { Interpolate = interpolate });
        var diagnostics = new List<OfficeDiagnostic>();

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            Background = OfficeColor.White, DiagnosticSink = diagnostics
        });
        Assert.Equal(OfficeColor.Red, raster.GetPixel(size / 2, size / 2));
        Assert.Empty(diagnostics);
    }

    [Fact]
    public void ImageOverALimitSetByTheCaller_IsLeftOutAndReported() {
        var drawing = new OfficeDrawing(16, 16);
        drawing.AddImage(OfficePngWriter.Encode(new OfficeRasterImage(64, 64, OfficeColor.Red)), "image/png",
            new OfficeImageProjection(new OfficeImagePlacement(0, 0, 16, 16)));
        var diagnostics = new List<OfficeDiagnostic>();

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions {
            Background = OfficeColor.White, MaxRasterPixels = 1_500, DiagnosticSink = diagnostics
        });
        Assert.Equal(OfficeColor.White, raster.GetPixel(8, 8));
        Assert.Equal(OfficeConversionLossKind.Omission, Assert.Single(diagnostics).LossKind);
    }
}
