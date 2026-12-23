using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

// Drawing onto a decoded image: overlays, lines, outlines and rectangles, cut at the image edges.
public class DrawingRasterImageDrawing {
    private static readonly OfficeColor Red = OfficeColor.FromRgb(255, 0, 0);
    private static readonly OfficeColor Blue = OfficeColor.FromRgb(0, 0, 255);

    private static OfficeRasterImage Gradient(int width, int height) {
        var image = new OfficeRasterImage(width, height);
        for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
                image.SetPixel(x, y, OfficeColor.FromRgb((byte)(x * 20), (byte)(y * 20), 100));
        return image;
    }

    [Theory]
    [InlineData(2, 3)]
    [InlineData(-3, -2)]
    [InlineData(7, 8)]
    [InlineData(40, 0)]
    public void OverlayKeepsItsPixelsAndIsCutAtTheEdges(int left, int top) {
        OfficeRasterImage overlay = Gradient(6, 5);
        var moved = new OfficeRasterImage(10, 10, OfficeColor.White);
        moved.DrawImage(overlay, OfficeTransform.Translate(left, top));
        var placed = new OfficeRasterImage(10, 10, OfficeColor.White);
        placed.DrawImage(overlay, left, top, 6D, 5D);

        for (int y = 0; y < 10; y++)
            for (int x = 0; x < 10; x++) {
                bool inside = x >= left && x < left + 6 && y >= top && y < top + 5;
                OfficeColor expected = inside ? overlay.GetPixel(x - left, y - top) : OfficeColor.White;
                Assert.Equal(expected, moved.GetPixel(x, y));
                Assert.Equal(expected, placed.GetPixel(x, y));
            }
    }

    [Fact]
    public void OverlayIsScaledTurnedAndBlended() {
        var overlay = new OfficeRasterImage(2, 1);
        overlay.SetPixel(0, 0, Red);
        overlay.SetPixel(1, 0, Blue);

        var scaled = new OfficeRasterImage(20, 10, OfficeColor.White);
        scaled.DrawImage(overlay, 0D, 0D, 20D, 10D, opacity: 0.5D);
        OfficeColor left = scaled.GetPixel(2, 5), right = scaled.GetPixel(17, 5);
        Assert.Equal(255, left.R);
        Assert.InRange(left.B, 126, 129);
        Assert.InRange(right.R, 126, 129);
        Assert.Equal(255, right.B);

        // A quarter turn clockwise puts the left pixel on top.
        var turned = new OfficeRasterImage(1, 2, OfficeColor.White);
        turned.DrawImage(overlay, new OfficeTransform(0D, 1D, -1D, 0D, 1D, 0D));
        Assert.Equal(Red, turned.GetPixel(0, 0));
        Assert.Equal(Blue, turned.GetPixel(0, 1));
    }

    [Fact]
    public void ImageDrawnOntoItselfUsesItsPixelsFromBefore() {
        OfficeRasterImage image = Gradient(8, 8), before = image.Clone();
        image.DrawImage(image, OfficeTransform.Translate(1D, 1D));
        for (int y = 1; y < 8; y++)
            for (int x = 1; x < 8; x++)
                Assert.Equal(before.GetPixel(x - 1, y - 1), image.GetPixel(x, y));
    }

    [Fact]
    public void LinesOutlinesAndRectanglesAreCutAtTheEdges() {
        var line = new OfficeRasterImage(10, 10, OfficeColor.White);
        line.DrawLine(-50D, 5D, 50D, 5D, Red, 2D);
        for (int x = 0; x < 10; x++) {
            Assert.Equal(OfficeColor.White, line.GetPixel(x, 3));
            Assert.Equal(Red, line.GetPixel(x, 4));
            Assert.Equal(Red, line.GetPixel(x, 5));
            Assert.Equal(OfficeColor.White, line.GetPixel(x, 6));
        }

        var outline = new OfficeRasterImage(10, 10, OfficeColor.White);
        outline.DrawPolygon(new[] { new OfficePoint(2D, 2D), new OfficePoint(20D, 2D), new OfficePoint(20D, 20D), new OfficePoint(2D, 20D) }, Red, 2D);
        Assert.Equal(Red, outline.GetPixel(6, 2));
        Assert.Equal(Red, outline.GetPixel(2, 6));
        Assert.Equal(OfficeColor.White, outline.GetPixel(6, 6));

        var filled = new OfficeRasterImage(4, 4, OfficeColor.White);
        filled.FillRectangle(2D, -5D, 10D, 7D, OfficeColor.FromRgba(255, 0, 0, 128));
        Assert.Equal(OfficeColor.White, filled.GetPixel(1, 1));
        Assert.Equal(OfficeColor.White, filled.GetPixel(2, 2));
        Assert.InRange(filled.GetPixel(3, 1).G, 126, 128);
    }

    [Fact]
    public void InvalidOrCancelledDrawingLeavesTheImageUnchanged() {
        OfficeRasterImage image = Gradient(6, 6), overlay = Gradient(2, 2);
        byte[] before = image.GetPixels();
        var cancelled = new CancellationToken(canceled: true);

        Assert.Throws<ArgumentNullException>(() => image.DrawImage(null!, 0D, 0D, 1D, 1D));
        Assert.Throws<ArgumentOutOfRangeException>(() => image.DrawImage(overlay, 0D, 0D, -1D, 1D));
        Assert.Throws<ArgumentOutOfRangeException>(() => image.DrawImage(overlay, 0D, 0D, 1D, 1D, opacity: 1.5D));
        Assert.Throws<ArgumentOutOfRangeException>(() => image.DrawLine(double.NaN, 0D, 5D, 5D, Red));
        Assert.Throws<ArgumentOutOfRangeException>(() => image.DrawPolygon(new[] { new OfficePoint(0D, 0D), new OfficePoint(5D, double.NaN) }, Red));
        Assert.Throws<ArgumentOutOfRangeException>(() => image.FillRectangle(0D, 0D, double.PositiveInfinity, 1D, Red));
        Assert.Throws<OperationCanceledException>(() => image.DrawImage(overlay, 0D, 0D, 2D, 2D, cancellationToken: cancelled));
        Assert.Throws<OperationCanceledException>(() => image.DrawPolygon(new[] { new OfficePoint(0D, 0D), new OfficePoint(5D, 5D) }, Red, cancellationToken: cancelled));
        image.DrawImage(overlay, 0D, 0D, 0D, 2D);
        image.DrawImage(overlay, 0D, 0D, 2D, 2D, opacity: 0D);

        Assert.Equal(before, image.GetPixels());
    }
}
