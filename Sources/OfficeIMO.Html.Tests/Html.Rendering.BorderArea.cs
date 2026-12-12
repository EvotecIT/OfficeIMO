using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlBorderAreaTests {
    [Theory]
    [InlineData("linear-gradient(blue,blue)")]
    [InlineData("blue")]
    public void TransparentBorderClipsTheBackgroundOutsideThePadding(string background) {
        var rendered = HtmlRenderTestDriver.Render(
            $"<div style='width:60px;height:30px;padding:5px;border:10px solid transparent;border-left-width:16px;background:{background};background-clip:border-area'></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 120, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(14, 20).R);
        Assert.Equal(255, raster.GetPixel(18, 20).R);
        Assert.Equal(255, raster.GetPixel(40, 20).R);
        Assert.Equal(0, raster.GetPixel(90, 20).R);
    }
}
