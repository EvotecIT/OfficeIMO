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
    // An empty block with a break on both sides leaves a blank page.
    [InlineData("<div style='display:flex'><div><p>A</p><div style='break-before:page;break-after:page'></div><p>B</p></div></div>", "A||B")]
    [InlineData("<div style='display:grid'><div><p>A</p><div style='break-before:page;break-after:page'></div><p>B</p></div></div>", "A||B")]
    // The side that the lower row asks for wins, in any source order.
    [InlineData("<div style='display:grid'><p style='grid-row:2;break-before:left'>B</p><p style='grid-row:1;break-after:right'>A</p></div>", "A|B")]
    // A page that ends at the gap before a forced break does not add an empty page.
    [InlineData("<div style='display:grid;row-gap:20px'><p style='height:200px'>A</p><p style='break-before:page'>B</p></div>", "A|B")]
    [InlineData("<div style='display:flex;flex-wrap:wrap;row-gap:20px'><p style='width:100%;height:190px'>A</p><p style='width:100%;break-before:page'>B</p></div>", "A|B")]
    [InlineData("<div style='display:grid;row-gap:20px'><p style='height:200px'>A</p><p>B</p></div>", "A|B")]
    [InlineData("<div style='display:grid;grid-template-rows:200px 20px;grid-template-columns:1fr 1fr;row-gap:20px;align-items:start'><p style='grid-row:span 2;widows:1;orphans:1'>1<br>2<br>3<br>4<br>5<br>6<br>7<br>8<br>9<br>10<br>11</p><p>A</p><p style='break-before:page'>B</p></div>", "1 A 2 3 4 5 6 7 8 9 10|11|B")]
    // The item beside the break continues past it.
    [InlineData("<div style='display:flex'><p>A<br>B</p><div><p>C</p><p class='b'>D</p></div></div>", "A C B|D")]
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

    /// <summary>The spacing around a break that an inline block rules out is the same as without the break.</summary>
    [Theory]
    [InlineData("display:grid;grid-template-columns:50px 1fr")]
    [InlineData("display:flex")]
    public void HtmlPagedContainers_CollapseMarginsAroundAnIgnoredBreak(string container) {
        double Distance(string breakBefore) {
            HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<!DOCTYPE html><style>@page{size:200px 200px;margin:0}body{margin:0}p{margin:0;font:16px/20px Arial}</style>"
                + "<section style='display:inline-block;height:150px'><div style='" + container + "'><p>S<br>S<br>S<br>S</p><div><p style='margin-bottom:16px'>A</p><p style='margin-top:18px;break-before:" + breakBefore + "'>B</p></div></div></section>",
                new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
            HtmlRenderText[] texts = EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).OfType<HtmlRenderText>().ToArray();
            return texts.Single(text => text.Text == "B").Y - texts.Single(text => text.Text == "A").Y;
        }

        Assert.Equal(Distance("auto"), Distance("page"), 3);
    }

    /// <summary>The shorter of two stretched tables keeps its box until the row ends, and empty rows keep their header.</summary>
    [Theory]
    [InlineData("display:grid;grid-template-columns:1fr 1fr")]
    [InlineData("display:flex")]
    public void HtmlPagedContainers_StretchAShorterTableBesideALongerOne(string container) {
        static string Table(string name, int rows, string text) => "<div style='flex:1'><table><thead><tr><th>" + name + "</th></tr></thead><tfoot><tr><td>F</td></tr></tfoot><tbody>"
            + string.Concat(Enumerable.Repeat("<tr><td>" + text + "</td></tr>", rows)) + "</tbody></table></div>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:200px 200px;margin:0}body{margin:0;font:16px/20px Arial}table{margin:0;border-spacing:0}td,th{padding:0;height:20px}main>*:first-child{background:#88ccff}</style>"
            + "<main style='" + container + "'>" + Table("Short", 3, "R") + Table("Long", 20, "") + "</main>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(new[] { 1, 0, 0 }, rendered.Pages.Select(page => CountText(page, "Short")));
        Assert.Equal(new[] { 1, 1, 1 }, rendered.Pages.Select(page => CountText(page, "Long")));
        Assert.Equal(new[] { 200D, 200D, 120D }, rendered.Pages.Select(page => Math.Round(EnumerateRenderVisuals(page.Scene)
            .OfType<HtmlRenderShape>().Where(shape => shape.Shape.FillColor == OfficeColor.FromRgb(0x88, 0xcc, 0xff))
            .Max(shape => Math.Min(page.Height, shape.Y + shape.Height)), 3)));

        static int CountText(HtmlRenderPage page, string value) =>
            EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderText>().Count(text => text.Text.Trim() == value);
    }

    [Fact]
    public void HtmlPagedContainers_KeepEveryLineOfACenteredSidebarBesideATable() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:200px 200px;margin:0}body,p{margin:0;font:16px/20px Arial}table{margin:0;border-spacing:0}td,th{padding:0}</style>"
            + "<main style='display:flex'><aside style='display:flex;flex-direction:column;justify-content:center'>"
            + string.Concat(Enumerable.Range(1, 9).Select(line => "<p>S" + line + "</p>")) + "</aside><table><thead><tr><th>H</th></tr></thead><tfoot><tr><td>F</td></tr></tfoot><tbody>"
            + string.Concat(Enumerable.Repeat("<tr><td>R</td></tr>", 30)) + "</tbody></table></main>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(Enumerable.Range(1, 9).Select(line => "S" + line), rendered.Pages.SelectMany(page => EnumerateRenderVisuals(page.Scene)
            .OfType<HtmlRenderText>().Where(text => text.Text.StartsWith("S", StringComparison.Ordinal)).OrderBy(text => text.Y).Select(text => text.Text)));
    }

    [Theory]
    [InlineData("display:grid")]
    [InlineData("display:flex")]
    public void HtmlPagedContainers_UseTheNamedPageOfContentInsideAnItem(string container) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<!DOCTYPE html><style>@page{size:200px 200px;margin:0}@page report{size:200px 120px}body{margin:0}</style>"
            + "<div style='" + container + "'><div><p>A</p><p style='page:report'>B</p></div></div>", new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(new[] { 200D, 120D }, rendered.Pages.Select(page => page.Height));
    }

    /// <summary>A column break in one flex item moves only the rest of that item to the next column.</summary>
    [Fact]
    public void HtmlPagedContainers_BreakColumnsInsideAFlexRow() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:400px 200px;margin:0}body,p{margin:0;font:16px/20px Arial}</style>"
            + "<div style='columns:2;column-gap:0;height:100px;column-fill:auto'><div style='display:flex'><div><p>A</p><p>B</p></div><div><p>C</p><p style='break-before:column'>D</p></div></div></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderText[] texts = EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).OfType<HtmlRenderText>().ToArray();
        Assert.Equal("A B C|D", string.Join("|", texts.GroupBy(text => text.X >= 200D).OrderBy(column => column.Key)
            .Select(column => string.Join(" ", column.OrderBy(text => text.X).Select(text => text.Text)))));
    }
}
