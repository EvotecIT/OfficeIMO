using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlColumnSpannerBalanceTests {
    [Fact]
    public void EmptyBlockBalancesBeforeSpannerEvenWithAutomaticFill() {
        var rendered = HtmlRenderTestDriver.Render(
            "<div style='columns:2;column-fill:auto;column-gap:0;width:60px;background:red'>" +
            "<div style='height:120px;background:green'></div>" +
            "<div style='column-span:all;height:10px;background:blue'></div></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 100, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        foreach (int x in new[] { 15, 45 }) {
            Assert.Equal(128, raster.GetPixel(x, 59).G);
            Assert.Equal(255, raster.GetPixel(x, 60).B);
        }
    }
}
