using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlEmptyRowBorderTests {
    [Theory]
    [InlineData(2)]
    [InlineData(5)]
    [InlineData(10)]
    public void TouchingRulesAcrossEmptyRowKeepBothVerticalEdges(int height) {
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 100, Margins = HtmlRenderMargins.All(0) };
        const string styles =
            "<style>table{border-collapse:collapse}td{padding:0;border:10px solid black;width:20px;height:10px}</style>";
        var rendered = HtmlRenderTestDriver.Render(styles +
            $"<table><tr><td></td></tr><tr style='height:{height}px'></tr><tr><td></td></tr></table>",
            options);
        var reference = HtmlRenderTestDriver.Render(styles +
            $"<table><tr><td style='border-bottom-width:{10 + height}px'></td></tr><tr><td></td></tr></table>", options);
        var expected = OfficeDrawingRasterRenderer.Render(reference.Pages[0].CreateDrawing());
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        for (int y = 16; y < 25 + height; y++) {
            Assert.Equal(expected.GetPixel(2, y), raster.GetPixel(2, y));
            Assert.Equal(expected.GetPixel(37, y), raster.GetPixel(37, y));
        }
    }
}
