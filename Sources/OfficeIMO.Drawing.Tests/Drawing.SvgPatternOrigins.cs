using System.Text;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingSvgPatternOriginsTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PatternContentStartsAtItsTileOrigin(bool stroke) {
        string shape = stroke ? "<path d='M0,20H100' stroke='url(#p)' stroke-width='10'/>" : "<rect width='100' height='40' fill='url(#p)'/>";
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='100' height='40'><defs><pattern id='p' patternUnits='userSpaceOnUse' x='15' y='0' width='20' height='40'><rect width='10' height='40' fill='red'/><rect x='10' width='10' height='40' fill='blue'/></pattern></defs>" + shape + "</svg>";
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out var drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        var raster = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(17, 20));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(27, 20));
        if (stroke) {
            Assert.Equal(0, raster.GetPixel(17, 12).A);
            Assert.Equal(OfficeColor.Red, raster.GetPixel(17, 16));
            Assert.Equal(0, raster.GetPixel(17, 28).A);
        }
    }

    [Theory]
    [InlineData("<rect x='900' y='900' width='40' height='40' fill='url(#p)'/>")]
    [InlineData("<path d='M900,920H940' stroke='url(#p)' stroke-width='40'/>")]
    public void FinePatternFillsASmallShapeInALargeDrawing(string shape) {
        // Repeating this tile over the whole drawing would exceed the tile limit.
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='1000' height='1000'><defs><pattern id='p' patternUnits='userSpaceOnUse' width='4' height='4'><rect width='2' height='4' fill='red'/><rect x='2' width='2' height='4' fill='blue'/></pattern></defs>" + shape + "</svg>";
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out var drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        var raster = OfficeDrawingRasterRenderer.Render(drawing!);
        foreach (int x in new[] { 900, 936 }) {
            foreach (int y in new[] { 901, 938 }) {
                Assert.Equal(OfficeColor.Red, raster.GetPixel(x, y));
                Assert.Equal(OfficeColor.Blue, raster.GetPixel(x + 2, y));
            }
        }
        Assert.Equal(0, raster.GetPixel(897, 920).A);
        Assert.Equal(0, raster.GetPixel(942, 920).A);
    }

    [Theory]
    [InlineData("0 0 123.45 20", "<rect x='3.37' width='120' height='20' fill='url(#p)'/>", 60, 10)]
    [InlineData("0 0 20 123.45", "<rect y='3.37' width='20' height='120' fill='url(#p)'/>", 10, 60)]
    [InlineData("0 0 123.45 20", "<path d='M3.37,10H123.37' stroke='url(#p)' stroke-width='20'/>", 60, 10)]
    public void PatternFillsAShapeNextToTheEdgeOfAFractionalDrawing(string viewBox, string shape, int x, int y) {
        string svg = $"<svg xmlns='http://www.w3.org/2000/svg' viewBox='{viewBox}'><defs><pattern id='p' patternUnits='userSpaceOnUse' width='10' height='10'><rect width='10' height='10' fill='red'/></pattern></defs>{shape}</svg>";
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out var drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        Assert.Equal(OfficeColor.Red, OfficeDrawingRasterRenderer.Render(drawing!).GetPixel(x, y));
    }

    [Theory]
    [InlineData("<rect width='1000' height='1000' fill='url(#outer)'/>", 1)]
    [InlineData("<path d='M0,500H1000' stroke='url(#outer)' stroke-width='1000'/>", 1)]
    [InlineData("<rect width='40' height='40' fill='url(#outer)'/>", 0)]
    [InlineData("<path d='M0,20H40' stroke='url(#outer)' stroke-width='40'/>", 0)]
    [InlineData("<rect width='1000' height='1000' fill='url(#masked)'/>", 1)]
    [InlineData("<rect width='1000' height='1000' fill='url(#deep)'/>", 1)]
    // 6 tiles of 100 tiles of 100 tiles, 60,606 in total, so the inner ones must not count twice.
    [InlineData("<rect width='180' height='280' fill='url(#deep)'/>", 0)]
    public void NestedPatternsMultiplyTheirTiles(string shape, int expectedUnsupported) {
        Assert.True(OfficeSvgDrawingReader.TryRead(NestedPatternSvg(shape), null, out _, out int unsupported));
        Assert.Equal(expectedUnsupported, unsupported);
    }

    [Fact]
    public void NestedPatternsShareOneTileBudgetPerDocument() {
        // Each shape alone is painted, so only their total can refuse the last ones. The drawing is low enough
        // to stay below the limit on intermediate surfaces.
        string shapes = string.Concat(Enumerable.Range(0, 24).Select(index => $"<rect x='{index * 41}' width='40' height='40' fill='url(#outer)'/>"));
        Assert.True(OfficeSvgDrawingReader.TryRead(NestedPatternSvg(shapes, height: 100), null, out var drawing, out int unsupported));
        Assert.InRange(unsupported, 1, 23);
        Assert.Equal(OfficeColor.Red, OfficeDrawingRasterRenderer.Render(drawing!).GetPixel(20, 20));
    }

    [Fact]
    public void DiscardedNestedPatternsLeaveTheTileBudgetToLaterShapes() {
        // The tile of "deep" holds painted patterns that are dropped with it, over and over.
        string refused = string.Concat(Enumerable.Repeat("<rect width='1000' height='1000' fill='url(#deep)'/>", 8));
        Assert.True(OfficeSvgDrawingReader.TryRead(NestedPatternSvg(refused + "<rect width='200' height='40' fill='url(#outer)'/>"), null, out var drawing, out int unsupported));
        Assert.Equal(8, unsupported);
        Assert.Equal(OfficeColor.Red, OfficeDrawingRasterRenderer.Render(drawing!).GetPixel(20, 20));
    }

    [Theory]
    [InlineData("<rect width='80' height='80' fill='url(#outer)'/>", 0)]
    [InlineData("<rect width='20' height='20' fill='url(#outer)' filter='url(#blur)'/>", 0)]
    // One copy of the fill fits the budget and the nine of a blur do not.
    [InlineData("<rect width='80' height='80' fill='url(#outer)' filter='url(#blur)'/>", 1)]
    // A mask is painted once, whatever the filter does.
    [InlineData("<rect width='80' height='80' fill='red' mask='url(#tiled)' filter='url(#blur)'/>", 0)]
    [InlineData("<rect width='80' height='80' fill='red' mask='url(#tiledPage)' filter='url(#blur)'/>", 0)]
    [InlineData("<g mask='url(#tiledPage)' filter='url(#blur)'><rect width='80' height='80' fill='red'/></g>", 0)]
    public void BlurChargesEveryCopyOfNestedPatternTiles(string shape, int expectedUnsupported) {
        Assert.True(OfficeSvgDrawingReader.TryRead(NestedPatternSvg(shape, height: 100), null, out var drawing, out int unsupported));
        Assert.Equal(expectedUnsupported, unsupported);
        Assert.InRange(OfficeDrawingRasterRenderer.Render(drawing!).GetPixel(10, 10).A, 200, 255);
    }

    private static byte[] NestedPatternSvg(string shapes, int height = 1000) => Encoding.UTF8.GetBytes(
        $"<svg xmlns='http://www.w3.org/2000/svg' width='1000' height='{height}'><defs>"
        + "<pattern id='inner' patternUnits='userSpaceOnUse' width='1' height='1'><rect width='1' height='1' fill='red'/></pattern>"
        + "<pattern id='outer' patternUnits='userSpaceOnUse' width='20' height='20'><g><rect width='20' height='20' fill='url(#inner)'/></g></pattern>"
        + "<mask id='mask' maskUnits='userSpaceOnUse' width='20' height='20'><rect width='20' height='20' fill='url(#inner)'/></mask>"
        + "<pattern id='masked' patternUnits='userSpaceOnUse' width='20' height='20'><rect width='20' height='20' fill='blue' mask='url(#mask)'/></pattern>"
        + "<pattern id='middle' patternUnits='userSpaceOnUse' width='10' height='10'><rect width='10' height='10' fill='url(#inner)'/></pattern>"
        + "<pattern id='deep' patternUnits='userSpaceOnUse' width='100' height='100'><rect width='100' height='100' fill='url(#middle)'/></pattern>"
        + "<filter id='blur' filterUnits='userSpaceOnUse' width='100' height='100'><feGaussianBlur stdDeviation='1'/></filter>"
        + "<mask id='tiled' mask-type='alpha'><rect width='80' height='80' fill='url(#outer)'/></mask>"
        + "<mask id='tiledPage' mask-type='alpha' maskUnits='userSpaceOnUse' x='0' y='0' width='80' height='80'><rect width='80' height='80' fill='url(#outer)'/></mask>"
        + "</defs>" + shapes + "</svg>");
}
