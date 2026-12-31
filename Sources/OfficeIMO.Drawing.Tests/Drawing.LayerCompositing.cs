using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class LayerCompositingTests {
    [Theory]
    [InlineData(1D, false)]
    [InlineData(1D, true)]
    [InlineData(0.4D, false)]
    [InlineData(0.4D, true)]
    public void LayerOnWholePixelsBlendsEveryPixelLikeASingleOne(double opacity, bool clipped) {
        const int Width = 40, Height = 6, OffsetX = 3, OffsetY = -1;
        var layer = new OfficeRasterImage(Width, Height);
        var actual = new OfficeRasterImage(Width, Height);
        var expected = new OfficeRasterImage(Width, Height);
        for (int y = 0; y < Height; y++) {
            for (int x = 0; x < Width; x++) {
                // Runs of clear, opaque and translucent paint, over a target that changes inside the runs.
                byte alpha = (byte)((x / 5 + y) % 4 == 0 ? 0 : (x / 5 + y) % 4 == 1 ? 255 : 90 + x / 10);
                layer.SetPixel(x, y, OfficeColor.FromRgba((byte)(x / 5 * 30), 120, (byte)(y * 40), alpha));
                OfficeColor backdrop = OfficeColor.FromRgba((byte)(x / 7 * 40), 200, 10, (byte)(x % 11 < 6 ? 255 : 60));
                actual.SetPixel(x, y, backdrop);
                expected.SetPixel(x, y, backdrop);
            }
        }

        var canvas = new OfficeRasterCanvas(actual);
        using (clipped ? canvas.PushClipRectangle(9D, 1D, 17D, 3D) : null) {
            canvas.DrawAffineImage(layer, OfficeTransform.Translate(OffsetX, OffsetY), opacity);
        }
        for (int y = 0; y < Height; y++) {
            for (int x = 0; x < Width; x++) {
                int sourceX = x - OffsetX, sourceY = y - OffsetY;
                if (sourceX < 0 || sourceY >= Height || clipped && (x < 9 || x >= 26 || y < 1 || y >= 4)) continue;
                OfficeColor paint = layer.GetPixel(sourceX, sourceY);
                expected.BlendPixel(x, y, OfficeColor.FromRgba(paint.R, paint.G, paint.B, (byte)Math.Round(paint.A * opacity)));
            }
        }

        Assert.Equal(expected.GetPixels(), actual.GetPixels());
    }
}
