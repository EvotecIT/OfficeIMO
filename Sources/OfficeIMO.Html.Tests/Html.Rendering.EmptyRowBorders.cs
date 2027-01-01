using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlEmptyRowBorderTests {
    [Fact]
    public void HiddenRowEdgesInterruptTheVerticalBorders() {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>table{border-collapse:collapse}td{padding:0;border:10px solid black;width:20px;height:10px}</style>" +
            "<table><tr><td></td></tr><tr style='height:30px;border-left:10px hidden;border-right:10px hidden'></tr><tr><td></td></tr></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 100, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(2, 35).R);
        Assert.Equal(255, raster.GetPixel(37, 35).R);
    }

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

    [Fact]
    public void RowWithoutItsLastCellDoesNotJoinTheVerticalEdgesAroundIt() {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>table{border-collapse:collapse}td{padding:0;border:10px solid black;border-block-color:blue;width:20px;height:10px}" +
            ".short td{height:0;border-width:0}</style>" +
            "<table><tr><td></td><td></td></tr><tr class='short'><td></td></tr><tr><td></td><td></td></tr></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 100, Margins = HtmlRenderMargins.All(0) });
        HtmlRenderShape Edge(int row) => Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "table:collapsed-border-v-2-" + row);
        // The vertical edges take the corners here, so they meet in the middle of the short row and do not overlap.
        HtmlRenderShape above = Edge(0), below = Edge(2);
        Assert.Equal(above.Y + above.Height, below.Y, 3);
    }

    [Fact]
    public void DoubleHorizontalRulesKeepTheGapAtTheEdges() {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>table{border-collapse:collapse}td{padding:0;border:10px solid black;border-style:double solid;width:20px;height:10px}</style>" +
            "<table><tr><td></td></tr><tr style='height:10px'></tr><tr><td></td></tr></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 100, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(2, 26).R);
        Assert.Equal(255, raster.GetPixel(37, 26).R);
    }
}
