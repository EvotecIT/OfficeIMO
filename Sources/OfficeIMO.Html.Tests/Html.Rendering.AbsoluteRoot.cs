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

    [Theory]
    [InlineData("")]
    [InlineData("position:absolute;left:0;top:0;")]
    public void BodyPaintsContentOverASinglePropagatedBackground(string position) {
        var rendered = HtmlRenderTestDriver.Render(
            "<!doctype html><html style='position:absolute;left:20px;top:10px;width:100px;height:60px'>" +
            $"<body style='{position}margin:0;width:80px;height:50px;background:rgba(255,0,0,.5)'>" +
            "<div style='width:10px;height:10px;background:blue'></div></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, ViewportHeight = 150, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(25, 15).B);
        Assert.Equal(raster.GetPixel(5, 25), raster.GetPixel(50, 25));
    }
}
