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
        Assert.True(pages.Length > 2);
        Assert.All(text, item => Assert.InRange(item.Y, 0D, 190D));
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

    /// <summary>A page break in a float with column breaks still starts a page.</summary>
    [Fact]
    public void HtmlColumnFloats_FollowTheirPageBreaks() {
        var text = RenderFragments("<div style='columns:2;column-gap:0'><div style='float:left;width:80px'><p>A0</p><p style='break-before:column'>B0</p>"
            + "<p style='break-before:page'>C0</p></div><p>T0</p></div>");

        Assert.Equal(0, Assert.Single(text, item => item.Text.Text == "A0").Page);
        Assert.Equal(1, Assert.Single(text, item => item.Text.Text == "C0").Page);
    }

    /// <summary>Content that ends in the last column of the last allowed page needs no page after it.</summary>
    [Theory]
    [InlineData("<div style='float:left;width:80px'><p>A0</p><p style='break-before:column'>B0</p></div><p>T0</p>")]
    [InlineData("<div style='display:flex'><div style='flex:1'>{table}</div><div style='flex:1'><p>B0</p></div></div>")]
    public void HtmlColumns_EndOnTheLastAllowedPage(string content) {
        var text = RenderFragments("<div style='columns:2;column-gap:0;column-fill:auto'>" + content.Replace("{table}", ParallelRegionTable("A", 14)) + "</div>", 1);

        Assert.True(Assert.Single(text, item => item.Text.Text is "A13" or "B0" && item.Text.X >= 200D).Page == 0);
    }

    /// <summary>The place of a box counts against the real heights of the pages.</summary>
    [Fact]
    public void HtmlPositionedBoxes_ReachTheLastAllowedPageBelowAShortFirstPage() {
        var text = RenderFragments("<style>@page{size:400px 300px;margin:0}@page:first{size:400px 100px}</style><p>Intro</p>"
            + "<div style='break-before:page;position:relative'><p>Second</p><div style='position:absolute;top:150px'>Box</div></div>", 2);

        var box = Assert.Single(text, item => item.Text.Text == "Box");
        Assert.Equal(1, box.Page);
        Assert.Equal(150D + Assert.Single(text, item => item.Text.Text == "Second").Y, box.Y, 1);
    }

    /// <summary>A running string changes on the page that shows the heading in the box.</summary>
    [Theory]
    [InlineData("")]
    [InlineData("position:relative")]
    public void HtmlPositionedBoxes_SetRunningStringsOnTheirOwnPages(string container) {
        var text = RenderFragments("<style>@page{size:400px 200px;margin:30px 0 0;@top-left{content:'Now ' string(chapter,last)}}h2{string-set:chapter content();margin:0;font:inherit}</style>"
            + "<div style='" + container + "'><p>Intro</p><div style='position:absolute;top:40px'><h2>One</h2><h2 style='break-before:page'>Two</h2></div></div>");

        Assert.Equal(1, Assert.Single(text, item => item.Text.Text == "Two").Page);
        Assert.Equal(new[] { "Now One", "Now Two" }, text.Where(item => item.Text.Text.StartsWith("Now", StringComparison.Ordinal)).OrderBy(item => item.Page).Select(item => item.Text.Text));
    }

    /// <summary>A page that only a positioned box or a relative offset needs starts with the running strings of the page before it.</summary>
    [Theory]
    [InlineData("<h2 style='position:fixed;top:0'>Fixed</h2><div style='position:absolute;top:40px'><h2>Box</h2>{lines}</div>", "Now Box", "Now Fixed")]
    [InlineData("<h2 style='position:absolute;top:40px'>Box</h2><p style='position:relative;top:200px'>Moved</p>", "Now Box", "Now Box")]
    public void HtmlPositionedBoxes_KeepRunningStringsOnAddedPages(string content, string first, string second) {
        var text = RenderFragments("<style>@page{size:400px 200px;margin:30px 0 0;@top-left{content:'Now ' string(chapter,last)}}h2{string-set:chapter content();margin:0;font:inherit}</style>"
            + content.Replace("{lines}", string.Concat(Enumerable.Range(0, 8).Select(index => "<p>L" + index + "</p>"))));

        Assert.Equal(new[] { first, second }, text.Where(item => item.Text.Text.StartsWith("Now", StringComparison.Ordinal)).OrderBy(item => item.Page).Select(item => item.Text.Text));
    }

    /// <summary>A cell that hides its overflow also clips the boxes that take their place from it.</summary>
    [Fact]
    public void HtmlTableCells_ClipTheirPositionedBoxes() {
        HtmlRenderDocument document = HtmlRenderTestDriver.Render(FragmentStyle + "<table><tr><td style='position:relative;overflow:hidden;height:40px;width:100px'>Cell"
            + "<div style='position:absolute;top:60px'>Low</div></td></tr></table>", new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        HtmlRenderClipGroup clip = Assert.Single(EnumerateRenderVisuals(document.Pages[0].Scene).OfType<HtmlRenderClipGroup>(),
            group => EnumerateRenderVisuals(group.Visuals).OfType<HtmlRenderText>().Any(text => text.Text == "Low"));
        Assert.Equal(40D, clip.ClipHeight, 1);
    }

    /// <summary>Tables, row groups and rows hold positioned boxes at their own edges, and a repeated header brings its box along.</summary>
    [Theory]
    [InlineData("<table style='position:relative'><tr><td>A{box:top:0}</td></tr><tr><td>B</td></tr></table>", "0:20")]
    [InlineData("<table style='position:relative'><tr><td>A{box:bottom:0}</td></tr><tr><td>B</td></tr></table>", "0:40")]
    [InlineData("<table style='position:relative'><caption>C</caption><tr><td>A{box:top:0}</td></tr></table>", "0:20")]
    [InlineData("<table><tr><td>A</td></tr><tr style='position:relative'><td>B{box:top:0}</td></tr></table>", "0:40")]
    [InlineData("<table><tr><td>A</td></tr><tbody style='position:relative'><tr><td>B{box:bottom:0}</td></tr><tr><td>C</td></tr></tbody></table>", "0:60")]
    [InlineData("<div style='display:table;position:relative'><div style='display:table-cell'>A{box:top:0}</div></div>", "0:20")]
    [InlineData("<table><tr><td>A</td></tr><tr style='position:relative'><td><p>B</p>{box:}</td></tr></table>", "0:60")]
    [InlineData("<table><thead style='position:relative'><tr><td>H{box:top:0}</td></tr></thead><tr><td>{lines}</td></tr></table>", "0:20 1:0")]
    [InlineData("<table><thead style='position:relative'><tr><td>H{box:top:0;z-index:-1}</td></tr></thead><tr><td>{lines}</td></tr></table>", "0:20 1:0")]
    [InlineData("<table><tfoot><tr style='position:relative'><td>F{box:top:0;z-index:-1}</td></tr></tfoot><tr><td>{lines}</td></tr></table>", "0:180 1:80")]
    [InlineData("<table style='position:relative;background:red'><tr><td>A{box:top:0;z-index:-1}</td></tr></table>", "0:20")]
    [InlineData("<table style='position:relative;z-index:0;background:red'><tr><td>A{box:top:0;z-index:-1}</td></tr></table>", "0:20")]
    [InlineData("<div style='height:20px'><table style='position:absolute;z-index:0;background:red'><tr style='position:relative'><td>A{box:top:0;z-index:-1}</td></tr></table></div>", "0:20")]
    public void HtmlTables_PlaceBoxesAtTheirOwnEdges(string content, string expected) {
        string page = System.Text.RegularExpressions.Regex.Replace(content, @"\{box:([^}]*)\}", "<div style='position:absolute;$1'>Box</div>")
            .Replace("{lines}", string.Concat(Enumerable.Range(0, 12).Select(index => "<p>L" + index + "</p>")));
        const string style = FragmentStyle + "<style>table,.t{border-collapse:collapse}td{padding:0;line-height:20px}</style><p>Intro</p>";
        var text = RenderFragments(style + page);

        double line = text.Single(item => item.Text.Text == "Intro").Y;
        Assert.Equal(expected, string.Join(" ", text.Where(item => item.Text.Text == "Box").OrderBy(item => item.Page)
            .Select(item => item.Page + ":" + Math.Round(item.Y - line))));
        // A negative z-index paints the box below the text of its header or footer on every page.
        if (content.Contains("z-index")) {
            Assert.All(text.GroupBy(item => item.Page), lines => Assert.Equal("Box", lines.First(item => item.Text.Text is "Box" or "H" or "F").Text.Text));
        }
        // It is below the background of the table too, unless the table has a stacking context of its own.
        if (content.Contains("background")) {
            foreach (HtmlRenderPage rendered in HtmlRenderTestDriver.Render(style + page, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages) {
                List<HtmlRenderVisual> paint = EnumerateRenderVisuals(rendered.Scene).ToList();
                int box = paint.FindIndex(visual => visual is HtmlRenderText { Text: "Box" });
                int background = paint.FindIndex(visual => visual is HtmlRenderShape shape && shape.Shape.FillColor == OfficeColor.Red);
                Assert.InRange(background, 0, int.MaxValue);
                Assert.Equal(content.Contains("z-index:0"), box > background);
            }
        }
    }

    /// <summary>A page of another width lays out the rest of a block again, but not the boxes at its top.</summary>
    [Theory]
    [InlineData("top:0", 0)]
    [InlineData("bottom:0", 1)]
    public void HtmlPositionedBoxes_AppearOnceOnPagesOfDifferentWidths(string place, int page) {
        var text = RenderFragments("<style>@page:first{margin-right:60px}td{padding:0;line-height:20px}</style><table style='position:relative;border-collapse:collapse'>"
            + string.Concat(Enumerable.Range(0, 14).Select(index => "<tr><td>R" + index + "</td></tr>"))
            + "<caption style='caption-side:bottom'>C<div style='position:absolute;" + place + "'>Box</div></caption></table>");

        Assert.Equal(page, Assert.Single(text, item => item.Text.Text == "Box").Page);
    }

    /// <summary>The box beside the rows does not repeat their header a second time.</summary>
    [Fact]
    public void HtmlColumns_RepeatTheHeaderOfATableWithALongBoxOnce() {
        var text = RenderFragments("<style>td{padding:0;line-height:20px}</style><div style='columns:2;column-fill:auto'><table style='border-collapse:collapse'><thead><tr><td>H</td></tr></thead>"
            + "<tr style='position:relative'><td>B<div style='position:absolute;top:0;left:40px'>"
            + string.Concat(Enumerable.Range(0, 14).Select(index => "<p>L" + index + "</p>")) + "</div></td></tr>"
            + string.Concat(Enumerable.Range(0, 11).Select(index => "<tr><td>R" + index + "</td></tr>")) + "</table></div>");

        Assert.Equal(2, text.Count(item => item.Text.Text == "H"));
        Assert.Equal(14, text.Count(item => item.Text.Text.StartsWith("L", StringComparison.Ordinal)));
    }

    /// <summary>A small table in a box of the header is not taken for the table that repeats.</summary>
    [Fact]
    public void HtmlColumns_RepeatAHeaderWithATableInItsBox() {
        var text = RenderFragments("<div style='columns:2;column-fill:auto'><table><thead><tr style='position:relative;opacity:.5'><td>H<div style='position:absolute;top:0;left:40px;z-index:-1'><table><tr><td>T</td></tr></table></div></td></tr></thead>"
            + string.Concat(Enumerable.Range(0, 12).Select(index => "<tr><td>R" + index + "</td></tr>")) + "</table></div>");

        Assert.Equal(2, text.Count(item => item.Text.Text == "H"));
        Assert.Equal(12, text.Count(item => item.Text.Text.StartsWith("R", StringComparison.Ordinal)));
    }

    /// <summary>A table clips its content at its own width, not at that of a box below it.</summary>
    [Fact]
    public void HtmlTables_ClipAtTheirOwnWidthAboveABox() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<table style='position:relative;overflow:hidden;width:200px'><tr><td>A<p style='position:absolute;z-index:-1;width:10px;margin:0'>B</p></td></tr></table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 400D });

        HtmlRenderClipGroup[] clips = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderClipGroup>().ToArray();
        Assert.NotEmpty(clips);
        Assert.All(clips, clip => Assert.Equal(200D, clip.ClipWidth, 1));
    }

    /// <summary>A box that reaches below its table in columns keeps its last lines.</summary>
    [Fact]
    public void HtmlColumns_ContinueBoxesBelowTheirTable() {
        var text = RenderFragments("<style>td{padding:0;line-height:20px}</style><div style='columns:2'><table style='border-collapse:collapse'><tr><td>A</td></tr>"
            + "<tr style='position:relative'><td>B<div style='position:absolute;top:0;left:40px'>"
            + string.Concat(Enumerable.Range(0, 7).Select(index => "<p>L" + index + "</p>")) + "</div></td></tr></table></div>");

        Assert.Equal(Enumerable.Range(0, 7).Select(index => "L" + index),
            text.Where(item => item.Text.Text.StartsWith("L", StringComparison.Ordinal)).OrderBy(item => item.Text.X).ThenBy(item => item.Y).Select(item => item.Text.Text));
    }

    /// <summary>A positioned box counts for the height of the columns around it and goes on in the next column and page.</summary>
    [Theory]
    [InlineData(10, 100D, 0)]
    [InlineData(24, 200D, 1)]
    public void HtmlColumns_ContinuePositionedBoxes(int lines, double height, int lastPage) {
        var text = RenderFragments("<div style='columns:2;column-gap:0'><div style='position:relative'><p>Flow</p><div style='position:absolute;top:0;left:80px'>"
            + string.Concat(Enumerable.Range(0, lines).Select(index => "<p>L" + index + "</p>")) + "</div></div></div>");

        int perColumn = (int)(height / 20D);
        double first = text.Single(item => item.Text.Text == "L0").Y;
        for (int index = 0; index < lines; index++) {
            var line = Assert.Single(text, item => item.Text.Text == "L" + index);
            Assert.Equal(index / perColumn / 2, line.Page);
            Assert.Equal(80D + 200D * (index / perColumn % 2), line.Text.X, 1);
            Assert.Equal(first + index % perColumn * 20D, line.Y, 1);
        }
        Assert.Equal(lastPage, text.Max(item => item.Page));
    }

    /// <summary>Pages divide a box that is positioned against the columns as a whole.</summary>
    [Fact]
    public void HtmlColumns_DivideTheirOwnPositionedBoxes() {
        var text = RenderFragments("<div style='columns:2;position:relative'><p>Flow</p><div style='position:absolute;top:40px'>"
            + string.Concat(Enumerable.Range(0, 12).Select(index => "<p>L" + index + "</p>")) + "</div></div>");

        Assert.Equal(new[] { 8, 4 }, text.Where(item => item.Text.Text.StartsWith("L", StringComparison.Ordinal)).GroupBy(item => item.Page).OrderBy(page => page.Key).Select(page => page.Count()));
    }

    private static IReadOnlyList<(int Page, double Y, HtmlRenderText Text)> RenderFragments(string body, int? maxPages = null) =>
        HtmlRenderTestDriver.Render(FragmentStyle + body, maxPages is { } limit ? new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, MaxPages = limit }
            : new HtmlRenderOptions { Mode = HtmlRenderMode.Paged }).Pages
            .SelectMany((page, index) => EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderText>().Select(text => (index, text.Y, text))).ToArray();
}
