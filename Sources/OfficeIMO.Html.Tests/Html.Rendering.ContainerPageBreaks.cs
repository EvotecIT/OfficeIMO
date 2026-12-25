using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    /// <summary>Page breaks that authors put on or inside grid and flex items, with the pages that a browser prints.</summary>
    [Theory]
    [InlineData("<div style='display:grid'><p>A</p><p class='b'>B</p><p>C</p></div>", "A|B C")]
    [InlineData("<div style='display:grid'><p style='break-after:page'>A</p><p>B</p></div><p>C</p>", "A|B C")]
    [InlineData("<div style='display:grid;grid-template-columns:1fr 1fr'><p>A</p><p>B</p><p>C</p><p class='b'>D</p></div>", "A B|C D")]
    [InlineData("<div style='display:flex;flex-wrap:wrap'><p>A</p><p>B</p><p>C</p><p class='b'>D</p></div>", "A B|C D")]
    [InlineData("<p>A</p><div style='display:flex'><p>B</p><p class='b'>C</p></div>", "A|B C")]
    [InlineData("<div style='display:flex'><p>A</p><div><p>B</p><p class='b'>C</p><p class='b'>D</p></div></div>", "A B|C|D")]
    [InlineData("<div style='display:grid'><div style='display:grid'><p>A</p><p class='b'>B</p></div><p class='b'>C</p></div>", "A|B|C")]
    // The item beside the break continues past it, so both stay whole.
    [InlineData("<div style='display:flex'><p>A<br>B</p><div><p>C</p><p class='b'>D</p></div></div>", "A C B D")]
    public void HtmlPagedContainers_BreakPagesBetweenAndInsideItems(string content, string expected) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:200px 200px;margin:0}body{margin:0}p{margin:0;width:100px;font:16px/20px Arial}.b{break-before:page}</style>" + content,
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(expected, string.Join("|", rendered.Pages.Select(page => string.Join(" ", EnumerateRenderVisuals(page.Scene)
            .OfType<HtmlRenderText>().OrderBy(text => text.Y).ThenBy(text => text.X).Select(text => text.Text.Trim())))));
    }

    [Theory]
    [InlineData("display:grid")]
    [InlineData("display:flex")]
    public void HtmlPagedContainers_KeepTheTopMarginAfterAPageBreakInsideAnItem(string style) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<!DOCTYPE html><style>@page{size:200px 200px;margin:0}body{margin:0}p{font:16px/20px Arial}</style>"
            + "<div style='" + style + "'><div><p style='margin:0 0 16px'>A</p><p style='margin:18px 0 0;break-before:page'>B</p></div></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        double Y(int page) => Assert.Single(EnumerateRenderVisuals(rendered.Pages[page].Scene).OfType<HtmlRenderText>()).Y;
        Assert.Equal(18D, Y(1) - Y(0), 3);
    }
}
