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
}
