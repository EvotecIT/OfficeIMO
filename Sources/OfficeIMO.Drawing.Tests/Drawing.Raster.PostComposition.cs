using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingRasterPostCompositionTests {
    [Fact]
    public void EveryPixelGetsTheConversionOfItsOwnColor() {
        const int side = 600, rows = side / 2;
        var picture = new OfficeRasterImage(side, side);
        // Far more colors than the renderer remembers, each of them twice and far apart.
        for (int y = 0; y < side; y++)
            for (int x = 0; x < side; x++)
                picture.SetPixel(x, y, OfficeColor.FromRgb((byte)x, (byte)(y % rows), (byte)(x / 256 * 16 + y % rows / 256)));
        var drawing = new OfficeDrawing(side, side);
        drawing.AddImage(OfficePngWriter.Encode(picture), "image/png", new OfficeImageProjection(new OfficeImagePlacement(0, 0, side, side)));
        OfficeRasterImage authored = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);
        var transform = new SwapChannels();
        drawing.SetPostCompositionColorTransform(transform);

        OfficeRasterImage converted = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);

        for (int y = 0; y < side; y++) {
            for (int x = 0; x < side; x++) {
                OfficeColor source = authored.GetPixel(x, y);
                Assert.Equal(transform.TryTransform(source, out OfficeColor expected) ? expected : source, converted.GetPixel(x, y));
            }
        }
    }

    [Fact]
    public void AnEmptyPageIsConvertedOnce() {
        var drawing = new OfficeDrawing(200, 100);
        var transform = new SwapChannels();
        drawing.SetPostCompositionColorTransform(transform);

        OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.FromRgb(10, 20, 30));

        Assert.Equal(OfficeColor.FromRgb(20, 30, 10), page.GetPixel(199, 99));
        Assert.Equal(1, transform.Calls);
    }

    private sealed class SwapChannels : IOfficePostCompositionColorTransform {
        internal int Calls { get; private set; }

        public bool TryTransform(OfficeColor source, out OfficeColor transformed) {
            Calls++;
            transformed = OfficeColor.FromRgb(source.G, source.B, source.R);
            return source.R % 5 != 1;
        }
    }
}
