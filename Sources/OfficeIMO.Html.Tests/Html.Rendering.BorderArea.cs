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

    [Theory]
    [InlineData("html", "blue")]
    [InlineData("body", "linear-gradient(blue,blue)")]
    public void PropagatedBackgroundStillCoversTheCanvas(string element, string paint) {
        var rendered = HtmlRenderTestDriver.Render(
            $"<style>{element}{{background:{paint};background-clip:border-area}}</style><div style='height:40px'></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 120, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(10, 10).R);
    }

    [Fact]
    public void InvalidOriginDoesNotReplaceTheContentBox() {
        var rendered = HtmlRenderTestDriver.Render(
            "<div style='padding:10px;width:40px;height:20px;background-image:linear-gradient(blue,blue);" +
            "background-repeat:no-repeat;background-origin:content-box;background-origin:border-area'></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 120, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(5, 5).R);
        Assert.Equal(0, raster.GetPixel(15, 15).R);
    }

    [Theory]
    [InlineData("tr")]
    [InlineData("tbody")]
    public void TableBackgroundUsesTheRowsOwnBorderArea(string selector) {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>table{border-collapse:collapse;width:100px}td{height:60px;padding:0}" +
            selector + "{border:10px solid transparent;background:blue;background-clip:border-area}</style>" +
            "<table><tbody><tr><td></td></tr></tbody></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 120, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(2, 2).R);
        Assert.Equal(0, raster.GetPixel(97, 2).R);
        Assert.Equal(0, raster.GetPixel(2, 77).R);
        Assert.Equal(0, raster.GetPixel(97, 77).R);
        Assert.Equal(0, raster.GetPixel(50, 8).R);
        Assert.Equal(255, raster.GetPixel(50, 12).R);
        Assert.Equal(255, raster.GetPixel(50, 30).R);
    }

    [Theory]
    [InlineData("tr")]
    [InlineData("tbody")]
    public void SeparateRowsIgnoreDeclaredBordersForPaddingBoxPaint(string selector) {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>table{border-collapse:separate;border-spacing:0;width:100px}td{height:60px;padding:0}" +
            selector + "{border:10px solid transparent;background:blue;background-clip:padding-box}</style>" +
            "<table><tbody><tr><td></td></tr></tbody></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 120, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(50, 5).R);
    }

    [Fact]
    public void OuterShadowDoesNotFillTheBorderAreaInterior() {
        var rendered = HtmlRenderTestDriver.Render(
            "<div style='width:40px;height:40px;background:blue;border:10px solid transparent;" +
            "background-clip:border-area;box-shadow:0px 0px 0px 0px black'></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 100, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(5, 25).R);
        Assert.Equal(255, raster.GetPixel(25, 25).R);
    }

    [Theory]
    [InlineData("tr")]
    [InlineData("tbody")]
    public void HiddenCellEdgeSuppressesTheCollapsedBackgroundBand(string selector) {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>table{border-collapse:collapse;width:100px}td{height:60px;padding:0;border-top:hidden}" +
            selector + "{border:10px solid transparent;background:blue;background-clip:border-area}</style>" +
            "<table><tbody><tr><td></td></tr></tbody></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 120, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(50, 3).R);
        Assert.Equal(0, raster.GetPixel(8, 30).R);
    }

    [Theory]
    [InlineData("tr", "blue")]
    [InlineData("tbody", "linear-gradient(blue,blue)")]
    public void BorderAreaFollowsIndividualCellSegments(string selector, string paint) {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>table{border-collapse:collapse;table-layout:fixed;width:100px}td{height:60px;padding:0}" +
            "td:first-child{border-top:hidden}" + selector + "{border-left:10px solid transparent;border-top:10px solid transparent;background:" + paint +
            ";background-clip:border-area}</style><table><tbody><tr><td></td><td></td></tr></tbody></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 120, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(2, 2).R);
        Assert.Equal(255, raster.GetPixel(25, 7).R);
        Assert.Equal(0, raster.GetPixel(75, 7).R);
    }

    [Fact]
    public void RepeatedHeaderBackgroundUsesTheOriginalBorderWinner() {
        string rows = string.Concat(Enumerable.Range(1, 16).Select(index => "<tr><td"
            + (index == 2 ? " style='border-top:20px solid transparent'" : "")
            + "><div>Body" + index + "</div></td></tr>"));
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:300px 200px;margin:10px}@page:first{size:320px 190px}" +
            "body{margin:0;font:10px/10px Arial}td,th{padding:4px;border:2px solid transparent}tr{break-inside:avoid}" +
            "thead tr{background:blue;background-clip:border-area}div{height:20px}</style>" +
            "<div style='height:90px'></div><table style='width:260px;table-layout:fixed;border-collapse:collapse'>" +
            "<thead><tr><th><div>Header</div></th></tr></thead><tbody>" + rows + "</tbody></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        var resumed = OfficeDrawingRasterRenderer.Render(rendered.Pages[1].CreateDrawing());
        var repeated = OfficeDrawingRasterRenderer.Render(rendered.Pages[2].CreateDrawing());
        Assert.Equal(0, resumed.GetPixel(200, 35).R);
        Assert.Equal(255, repeated.GetPixel(200, 35).R);
        Assert.Equal(0, repeated.GetPixel(200, 40).R);
    }
}
