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
    [InlineData("<rect width='40' height='40' fill='url(#outer)'/>", 4, 1)]
    [InlineData("<path d='M0,20H40' stroke='url(#outer)' stroke-width='40'/>", 4, 1)]
    [InlineData("<rect width='40' height='40' fill='url(#outer)'/>", 20, 0)]
    public void NestedPatternsCountTheTilesOfTheWholeDrawing(string shape, int outer, int expectedUnsupported) {
        // Tiles of nested patterns multiply, so a small shape does not allow finer ones than the drawing does.
        string svg = $"<svg xmlns='http://www.w3.org/2000/svg' width='1000' height='1000'><defs><pattern id='inner' patternUnits='userSpaceOnUse' width='1' height='1'><rect width='1' height='1' fill='red'/></pattern><pattern id='outer' patternUnits='userSpaceOnUse' width='{outer}' height='{outer}'><g opacity='0.5'><rect width='{outer}' height='{outer}' fill='url(#inner)'/></g></pattern></defs>{shape}</svg>";
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out _, out int unsupported));
        Assert.Equal(expectedUnsupported, unsupported);
    }
}
