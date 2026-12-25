using OfficeIMO.Drawing;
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

    [Theory]
    [InlineData("display:grid", "break-after:avoid", "")]
    [InlineData("display:grid", "", "break-before:avoid")]
    [InlineData("display:flex;flex-wrap:wrap", "break-after:avoid", "")]
    [InlineData("display:flex;flex-wrap:wrap", "", "break-before:avoid")]
    public void HtmlPagedContainers_KeepAHeadingRowWithTheTextBelowIt(string container, string heading, string body) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:200px 200px;margin:0}body,p,h2{margin:0;font:16px/20px Arial}section>*{width:100%}</style>"
            + "<section style='" + container + "'><div style='height:180px'>A</div><h2 style='" + heading + "'>B</h2>"
            + "<div style='" + body + "'><p>C</p><p>D</p></div></section>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal("A|B C D", string.Join("|", rendered.Pages.Select(page => string.Join(" ", EnumerateRenderVisuals(page.Scene)
            .OfType<HtmlRenderText>().OrderBy(text => text.Y).Select(text => text.Text.Trim())))));
    }

    /// <summary>A stretched sidebar follows the row, which repeated headers and footers make taller.</summary>
    [Theory]
    [InlineData("display:grid;grid-template-columns:50px 1fr")]
    [InlineData("display:flex")]
    public void HtmlPagedContainers_RepeatTableHeadersBesideAStretchedSidebar(string container) {
        string rows = string.Concat(Enumerable.Range(1, 20).Select(row => "<tr><td>R" + row + "</td></tr>"));
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:200px 200px;margin:0}body{margin:0;font:16px/20px Arial}table{border-spacing:0}td,th{padding:0}aside{width:50px;background:#88ccff}</style>"
            + "<main style='" + container + "'><aside>S</aside><div><table><thead><tr><th>H</th></tr></thead><tfoot><tr><td>F</td></tr></tfoot><tbody>"
            + rows + "</tbody></table></div></main>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        string[] Texts(int page) => EnumerateRenderVisuals(rendered.Pages[page].Scene).OfType<HtmlRenderText>()
            .Where(text => text.X >= 50D).OrderBy(text => text.Y).Select(text => text.Text.Trim()).ToArray();
        Assert.Equal(3, rendered.Pages.Count);
        Assert.Equal(new[] { "H", "R1", "R2", "R3", "R4", "R5", "R6", "R7", "R8", "F" }, Texts(0));
        Assert.Equal(new[] { "H", "R9", "R10", "R11", "R12", "R13", "R14", "R15", "R16", "F" }, Texts(1));
        Assert.Equal(new[] { "H", "R17", "R18", "R19", "R20", "F" }, Texts(2));
        Assert.Equal(new[] { 200D, 200D, 120D }, rendered.Pages.Select(page => Math.Round(EnumerateRenderVisuals(page.Scene)
            .OfType<HtmlRenderShape>().Where(shape => shape.Shape.FillColor == OfficeColor.FromRgb(0x88, 0xcc, 0xff))
            .Max(shape => Math.Min(page.Height, shape.Y + shape.Height)), 3)));
    }

    [Theory]
    [InlineData("display:grid")]
    [InlineData("display:flex;flex-wrap:wrap")]
    public void HtmlPagedContainers_RepeatTheHeaderOfATableAloneInItsRow(string container) {
        string rows = string.Concat(Enumerable.Range(1, 12).Select(row => "<tr><td>R" + row + "</td></tr>"));
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:200px 200px;margin:0}body,p{margin:0;font:16px/20px Arial}table{border-spacing:0}td,th{padding:0}main>*{width:100%}</style>"
            + "<main style='" + container + "'><p>A</p><table><thead><tr><th>H</th></tr></thead><tbody>" + rows + "</tbody></table><p>Z</p></main>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal("A H R1 R2 R3 R4 R5 R6 R7 R8|H R9 R10 R11 R12 Z", string.Join("|", rendered.Pages.Select(page =>
            string.Join(" ", EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderText>().OrderBy(text => text.Y).Select(text => text.Text.Trim())))));
    }
}
