using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private const string ThreeColumns = "display:grid;grid-template-columns:100px 100px 100px";

    private static string CellImage(string style, int width = 500, int height = 400) =>
        "<img style='" + style + "' src='data:image/png;base64,"
            + Convert.ToBase64String(OfficePngWriter.Encode(new OfficeRasterImage(width, height, OfficeColor.Red))) + "'>";

    /// <summary>Percentages of a grid item refer to its cell, and an image keeps its own size and ratio there.</summary>
    [Theory]
    [InlineData("width:100%", 500, 400, 100D, 80D)]
    [InlineData("width:50%", 500, 400, 50D, 40D)]
    [InlineData("max-width:100%", 500, 400, 100D, 80D)]
    [InlineData("max-width:100%", 30, 20, 30D, 20D)]
    [InlineData("width:90px", 500, 400, 90D, 72D)]
    [InlineData("", 30, 20, 30D, 20D)]
    public void HtmlGrid_SizesImagesByTheirCell(string style, int width, int height, double expectedWidth, double expectedHeight) {
        string image = CellImage(style, width, height);
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}</style><div style='" + ThreeColumns + "'>"
            + image + image + image + "</div>", 400D);
        HtmlRenderImage[] images = rendered.Pages[0].Visuals.OfType<HtmlRenderImage>().OrderBy(visual => visual.X).ToArray();

        Assert.Equal(3, images.Length);
        for (int index = 0; index < images.Length; index++) {
            Assert.Equal(index * 100D, images[index].X, 1);
            Assert.Equal(expectedWidth, images[index].Width, 1);
            Assert.Equal(expectedHeight, images[index].Height, 1);
        }
    }

    [Theory]
    [InlineData("width:50%", 50D)]
    [InlineData("max-width:40%", 40D)]
    [InlineData("min-width:120%", 120D)]
    public void HtmlGrid_ResolvesPercentageWidthsOfBoxesAgainstTheirCell(string style, double expected) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}</style><div style='" + ThreeColumns + "'>"
            + "<div id='a' style='background:#eee;height:10px;" + style + "'></div></div>", 400D);
        Assert.Equal(expected, FindFlexShape(rendered, "div#a").Width, 1);
    }

    [Fact]
    public void HtmlFlex_ShrinksAFullWidthImageForTheMinimumWidthOfItsSibling() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}</style><div style='display:flex;width:300px'>"
            + CellImage("width:100%", 30, 20) + "<div id='a' style='flex:1;min-width:60px;height:10px;background:#eee'></div></div>", 400D);
        Assert.Equal(240D, Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderImage>()).Width, 1);
        Assert.Equal(240D, FindFlexShape(rendered, "div#a").X, 1);
    }
}
