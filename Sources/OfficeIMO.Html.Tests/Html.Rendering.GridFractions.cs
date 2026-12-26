using OfficeIMO.Html;
using System;
using System.Linq;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlRenderingTests {
    /// <summary>Each item has one 10px line, and the last value is the top of the text below the grid.</summary>
    [Theory]
    [InlineData("min-height:100px;grid-template-rows:auto 1fr auto", 0D, 10D, 90D, 100D)]
    [InlineData("min-height:100px;grid-auto-rows:1fr;row-gap:5px", 0D, 35D, 70D, 100D)]
    [InlineData("min-height:20px;grid-template-rows:auto 1fr auto", 0D, 10D, 20D, 30D)]
    [InlineData("max-height:50px;grid-template-rows:1fr 10fr 10px", 0D, 10D, 40D, 50D)]
    [InlineData("height:100px;grid-template-rows:.2fr .3fr 10px", 0D, 18D, 45D, 100D)]
    [InlineData("grid-template-rows:1fr 2fr 1fr", 0D, 10D, 30D, 40D)]
    public void HtmlGrid_SharesHeightBetweenRowsInFractions(string grid, double first, double second, double third, double after) {
        HtmlRenderText[] texts = RenderGridFractions(grid);

        Assert.Equal(new[] { first, second, third, after }, texts.Select(text => Math.Round(text.Y - texts[0].Y, 3)));
    }

    [Theory]
    [InlineData(".2fr .3fr 100px", 40D, 100D)]
    [InlineData("1fr 3fr 100px", 50D, 200D)]
    public void HtmlGrid_LeavesSpaceFreeWhenColumnFractionsAddUpToLessThanOne(string columns, double second, double third) {
        HtmlRenderText[] texts = RenderGridFractions("width:300px;grid-template-columns:" + columns);

        Assert.Equal(new[] { 0D, second, third }, texts.Take(3).Select(text => Math.Round(text.X - texts[0].X, 3)));
    }

    private static HtmlRenderText[] RenderGridFractions(string grid) => EnumerateRenderVisuals(Assert.Single(HtmlRenderTestDriver.Render(
        "<!DOCTYPE html><style>@page{size:400px 400px;margin:0}body,p{margin:0;font:10px/10px Arial}</style><main style='display:grid;"
        + grid + "'><p>A</p><p>B</p><p>C</p></main><p>D</p>", new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages).Scene)
        .OfType<HtmlRenderText>().OrderBy(text => text.Text, StringComparer.Ordinal).ToArray();
}
