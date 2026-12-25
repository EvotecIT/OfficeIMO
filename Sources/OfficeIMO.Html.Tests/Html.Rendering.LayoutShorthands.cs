using OfficeIMO.Html;
using System;
using System.Linq;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlRenderingTests {
    /// <summary>Four 10px items in a grid that is 400px wide, as x,y of each item.</summary>
    [Theory]
    [InlineData("grid-template:40px 20px / 1fr 3fr", "0,0 100,0 0,40 100,40")]
    [InlineData("grid:40px 20px / 1fr 3fr", "0,0 100,0 0,40 100,40")]
    [InlineData("grid-template:\"a a\"30px\"b c\"50px/100px 1fr", "0,0 100,0 0,30 100,30")]
    [InlineData("grid:auto-flow 30px / 1fr 1fr", "0,0 200,0 0,30 200,30")]
    [InlineData("grid:20px 20px / auto-flow 80px", "0,0 0,20 80,0 80,20")]
    [InlineData("--c:1fr 3fr;grid-template:30px / var(--c)", "0,0 100,0 0,30 100,30")]
    // The later declaration wins, a shorthand resets what it leaves out, and an invalid one changes nothing.
    [InlineData("grid-template:20px / 1fr 1fr;grid-template-columns:100px 200px", "0,0 100,0 0,20 100,20")]
    [InlineData("grid-auto-rows:50px;grid-auto-flow:column;grid:20px / 1fr 1fr", "0,0 200,0 0,20 200,20")]
    [InlineData("grid-template-columns:1fr 1fr;grid-template:40px 20px", "0,0 200,0 0,10 200,10")]
    [InlineData("grid-template-columns:100px 200px;grid:auto-flow bogus / 1fr", "0,0 100,0 0,10 100,10")]
    [InlineData("grid-template-columns:100px 200px;grid:30px auto-flow / 1fr;grid:auto-flow 30px dense / 1fr", "0,0 100,0 0,10 100,10")]
    [InlineData("grid:dense auto-flow 30px / 1fr 1fr", "0,0 200,0 0,30 200,30")]
    [InlineData("grid-template-columns:100px 200px;grid-auto-rows:minmax(30px,auto) calc(10px + 10px);grid-auto-rows:none", "0,0 100,0 0,30 100,30")]
    [InlineData("grid-template-columns:100px 100px;gap:5px;grid-gap:10px 20px;grid-column-gap:30px", "0,0 130,0 0,20 130,20")]
    public void HtmlGrid_ReadsTemplateAndGapShorthands(string style, string expected) {
        Assert.Equal(expected, LayoutShorthandPositions("<main style='display:grid;width:400px;" + style + "'><p>A</p><p>B</p><p>C</p><p>D</p></main>"));
        Assert.Equal(expected, LayoutShorthandPositions("<style>main{display:grid;width:400px;" + style + "}</style><main><p>A</p><p>B</p><p>C</p><p>D</p></main>"));
    }

    [Fact]
    public void HtmlGrid_KeepsTheFlowBeforeAnInvalidOneInAStylesheet() =>
        Assert.Equal("0,0 0,10 80,0", LayoutShorthandPositions("<style>main{display:grid;width:400px;grid:10px 10px / auto-flow 80px;grid-auto-flow:column dense !important;grid-auto-flow:row column !important}</style>"
            + "<main><p>A</p><p>B</p><p>C</p></main>"));

    [Fact]
    public void HtmlGrid_PlacesItemsInTheAreasOfATemplateShorthand() =>
        Assert.Equal("100,30 0,30 0,0", LayoutShorthandPositions("<main style='display:grid;width:400px;grid-template:[top] \"head head\" 30px [middle] \"side main\" / 100px 1fr'>"
            + "<p style='grid-area:main'>A</p><p style='grid-area:side'>B</p><p style='grid-area:head'>C</p></main>"));

    [Theory]
    [InlineData("inset:10px auto auto 20px", "20,10")]
    [InlineData("--i:12px;inset:var(--i) auto auto var(--i)", "12,12")]
    [InlineData("top:5px;inset:20px auto auto 0;left:50px", "50,20")]
    [InlineData("inset:auto auto 0 30px", "30,90")]
    [InlineData("left:20px;left:bogus;top:calc(10% + 5px);top:5;inset:1px 2px bogus", "20,15")]
    [InlineData("left:-3px;top:-0.5em;left:20", "-3,-5")]
    public void HtmlPositioning_ReadsInsetWithAutomaticSides(string style, string expected) {
        Assert.Equal(expected, LayoutShorthandPositions("<main style='position:relative;height:100px'><p style='position:absolute;" + style + "'>A</p></main>"));
        Assert.Equal(expected, LayoutShorthandPositions("<style>main{position:relative;height:100px}p{position:absolute;" + style + "}</style><main><p>A</p></main>"));
    }

    private static string LayoutShorthandPositions(string content) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:500px 400px;margin:0}body,p{margin:0;font:10px/10px Arial}</style>" + content, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        HtmlRenderText[] texts = EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).OfType<HtmlRenderText>()
            .OrderBy(text => text.Text, StringComparer.Ordinal).ToArray();
        double top = content.IndexOf("position:absolute", StringComparison.Ordinal) >= 0 ? 0D : texts.Min(text => text.Y);
        return string.Join(" ", texts.Select(text => Math.Round(text.X) + "," + Math.Round(text.Y - top)));
    }
}
