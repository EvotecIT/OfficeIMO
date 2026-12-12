using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlAbsoluteRootTests {
    [Theory]
    [InlineData("left:50px;top:30px")]
    [InlineData("right:88px;bottom:58px")]
    public void RootBorderUsesInitialContainingBlockAndLeavesCanvasBackground(string insets) {
        var rendered = HtmlRenderTestDriver.Render(
            $"<!doctype html><html style='position:absolute;{insets};width:50px;height:50px;border:6px solid black;background:yellow'><body></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, ViewportHeight = 150, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(52, 32).R);
        Assert.Equal(0, raster.GetPixel(109, 89).R);
        Assert.Equal(255, raster.GetPixel(49, 29).R);
        Assert.Equal(0, raster.GetPixel(49, 29).B);
    }
}
