using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private const string FragmentStyle = "<!DOCTYPE html><style>@page{size:400px 200px;margin:0}body,p{margin:0;font:10px/20px Arial}table{border-spacing:0}td,th{padding:0;height:20px}</style>";

    /// <summary>An absolutely positioned box that is taller than its page continues on the next ones, with its table headers and breaks.</summary>
    [Theory]
    [InlineData("position:relative", "top:40px", 0)]
    [InlineData("", "top:40px", 0)]
    [InlineData("position:relative;overflow:hidden;height:900px", "top:40px", 0)]
    [InlineData("position:relative", "top:240px", 1)]
    public void HtmlPositionedBoxes_ContinueOnTheNextPages(string container, string place, int firstPage) {
        var text = RenderFragments("<p>Intro</p><div style='" + container + "'><div style='position:absolute;left:200px;" + place + "'>"
            + ParallelRegionTable("A", 24) + "<p style='break-before:page'>New</p></div></div><p>End</p>");

        for (int index = 0; index < 24; index++) Assert.Single(text, item => item.Text.Text == "A" + index);
        int[] pages = text.Where(item => item.Text.Text.StartsWith("A", StringComparison.Ordinal)).Select(item => item.Page).Distinct().ToArray();
        Assert.Equal(firstPage, pages[0]);
        Assert.Equal(pages, text.Where(item => item.Text.Text == "AH").Select(item => item.Page));
        Assert.Equal(pages[pages.Length - 1] + 1, Assert.Single(text, item => item.Text.Text == "New").Page);
        // The box takes no room in the text around it.
        if (!container.Contains("height", StringComparison.Ordinal)) Assert.Equal(0, Assert.Single(text, item => item.Text.Text == "End").Page);
    }

    /// <summary>A column break in a float moves only the rest of the float. The text beside it goes on in its own column.</summary>
    [Theory]
    [InlineData(8, 1)]
    [InlineData(1, 1)]
    [InlineData(0, 1)]
    [InlineData(30, 2)]
    public void HtmlColumnFloats_ContinueInTheNextColumn(int lines, int pages) {
        var text = RenderFragments("<div style='columns:2;column-gap:0'><div style='float:left;width:80px'><p>A0</p><p>A1</p><p style='break-before:column'>B0</p><p>B1</p></div>"
            + string.Concat(Enumerable.Range(0, lines).Select(index => "<p>T" + index + "</p>")) + "</div>");

        HtmlRenderText Find(string value) => Assert.Single(text, item => item.Text.Text == value).Text;
        Assert.All(text.Where(item => item.Text.Text[0] is 'A' or 'B'), item => Assert.Equal(0, item.Page));
        Assert.True(Find("A1").X < 200D);
        Assert.True(Find("B0").X >= 200D);
        Assert.Equal(Find("A0").Y, Find("B0").Y, 1);
        Assert.Equal(Find("A1").Y, Find("B1").Y, 1);
        Assert.Equal(pages, text.Max(item => item.Page) + 1);
        // The first column has room for more than eight lines beside the float.
        for (int index = 0; index < Math.Min(lines, 8); index++) Assert.Equal(Find("T" + index).X % 200D, 80D, 1);
        if (lines > 0) Assert.True(Find("T" + Math.Min(2, lines - 1)).X < 200D);
    }

    /// <summary>Rows inside a box of fixed height and inside columns fill each page or column on their own and repeat the headers of their tables.</summary>
    [Theory]
    [InlineData("height:900px", "display:flex")]
    [InlineData("height:100px", "display:flex")]
    [InlineData("height:900px;overflow:hidden", "display:grid;grid-template-columns:1fr 1fr")]
    [InlineData("columns:2;column-gap:0", "display:flex")]
    [InlineData("columns:2;column-gap:0", "display:grid;grid-template-columns:1fr 1fr")]
    public void HtmlParallelRows_RepeatHeadersInsideFixedBoxesAndColumns(string container, string row) {
        var text = RenderFragments("<p>Intro</p><div style='" + container + "'><p>First</p><div style='" + row + "'><div style='flex:1'>" + ParallelRegionTable("A", 23)
            + "</div><div style='flex:1;line-height:33px'>" + ParallelRegionTable("B", 14) + "</div></div></div>");

        foreach ((string name, int count) in new[] { ("A", 23), ("B", 14) }) {
            for (int index = 0; index < count; index++) Assert.Single(text, item => item.Text.Text == name + index);
            var parts = text.Where(item => item.Text.Text.StartsWith(name, StringComparison.Ordinal)).GroupBy(item => (item.Page, Column: container.StartsWith("columns", StringComparison.Ordinal) && item.Text.X >= 200D)).ToArray();
            Assert.True(parts.Length > 1);
            // The rows start below the text before them, and go on in the next column of the same page.
            Assert.Equal((0, false), parts[0].Key);
            if (container.StartsWith("columns", StringComparison.Ordinal)) Assert.Equal((0, true), parts[1].Key);
            Assert.All(parts, part => Assert.Equal(name + "H", part.OrderBy(item => item.Y).First().Text.Text));
            // Each block fills the page or column on its own, whatever the row heights of the block beside it.
            Assert.All(parts.Take(parts.Length - 1), part => Assert.True(part.Max(item => item.Y) >= (name == "A" ? 160D : 130D)));
        }
    }

    private static IReadOnlyList<(int Page, double Y, HtmlRenderText Text)> RenderFragments(string body) =>
        HtmlRenderTestDriver.Render(FragmentStyle + body, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages
            .SelectMany((page, index) => EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderText>().Select(text => (index, text.Y, text))).ToArray();
}
