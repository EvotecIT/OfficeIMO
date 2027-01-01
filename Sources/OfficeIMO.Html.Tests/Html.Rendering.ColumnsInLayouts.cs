using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlRenderingTests {
    private const string ColumnLayoutStyle = ".c{columns:2;column-gap:20px;column-fill:auto}.f{display:flex}.f>*{flex:1 1 0;min-width:0}";

    /// <summary>A page holds ten lines, so each column has the header, eight rows and the footer.</summary>
    [Fact]
    public void HtmlColumns_RepeatTheHeaderAndFooterOfATableInEachColumn() {
        (int Page, double Y, string Text)[] lines = RenderColumnLayout("<div class='c'>" + ParallelRegionTable("A", 20).Replace("</thead>", "</thead><tfoot><tr><td>AF</td></tr></tfoot>") + "</div>");

        Assert.Equal(3, lines.Count(line => line.Text == "AH"));
        Assert.Equal(new[] { 180D, 180D, 100D }, lines.Where(line => line.Text == "AF").Select(line => line.Y));
        Assert.Equal((0, 20D), Place(lines, "A8"));
        Assert.Equal((1, 20D), Place(lines, "A16"));
    }

    /// <summary>The footer fits a quarter of the 200px column in which the table starts, but not of the shorter columns before it.</summary>
    [Fact]
    public void HtmlColumns_MeasureRepeatedFootersInTheColumnWhereTheTableStarts() {
        (int Page, double Y, string Text)[] lines = RenderColumnLayout(ColumnLayoutLines("i", 5) + "<div class='c'>" + ColumnLayoutLines("a", 10)
            + ParallelRegionTable("A", 12).Replace("</thead>", "</thead><tfoot><tr><td style='height:40px'>AF</td></tr></tfoot>") + "</div>");

        Assert.Equal(2, lines.Count(line => line.Text == "AF"));
    }

    [Fact]
    public void HtmlRows_FollowPageBreaksInShortColumns() {
        (int Page, double Y, string Text)[] lines = RenderColumnLayout("<div class='f'><div class='c'><p>a</p><p style='break-before:page'>b</p></div><p>side</p></div><p>End</p>");

        Assert.Equal((0, 0D), Place(lines, "side"));
        Assert.Equal((1, 0D), Place(lines, "b"));
        Assert.Equal((1, 20D), Place(lines, "End"));
    }

    [Fact]
    public void HtmlColumns_FillEachPageBesideATableInAFlexRow() {
        (int Page, double Y, string Text)[] lines = RenderColumnLayout("<div class='f'><div><div class='c'>" + ColumnLayoutLines("a", 25) + "</div></div><div>"
            + ParallelRegionTable("B", 12) + "</div></div><p>End</p>");

        Assert.Equal((0, 0D), Place(lines, "a10"));
        Assert.Equal((1, 0D), Place(lines, "a20"));
        Assert.Equal(2, lines.Count(line => line.Text == "BH"));
        Assert.Equal((1, 20D), Place(lines, "B9"));
        Assert.Equal((1, 100D), Place(lines, "End"));
    }

    /// <summary>The second row starts at one place in both subgrids, below the longer content with its repeated groups.</summary>
    [Fact]
    public void HtmlSubgrid_KeepsSharedRowsTogetherWhenTablesRepeatTheirHeaders() {
        (int Page, double Y, string Text)[] lines = RenderColumnLayout("<style>.s{display:grid;grid-template-columns:150px 150px}"
            + ".s>*{display:grid;grid-row:span 2;grid-template-rows:subgrid}</style><div class='s'><section><div>" + ParallelRegionTable("A", 12)
            + "</div><p>left</p></section><section><div>" + ParallelRegionTable("B", 9) + "</div><p>right</p></section></div><p>End</p>");

        Assert.Equal(2, lines.Count(line => line.Text == "AH"));
        Assert.Single(lines, line => line.Text == "BH");
        Assert.Equal(Place(lines, "left"), Place(lines, "right"));
        Assert.Equal((1, 90D), Place(lines, "left"));
        Assert.Equal((1, 110D), Place(lines, "End"));
    }

    /// <summary>A shared row starts at one place in both subgrids, also when only one of them has no room left on the page.</summary>
    [Theory]
    [InlineData("break-inside:avoid", 2, 0D)]
    [InlineData("", 1, 150D)]
    public void HtmlSubgrid_StartsASharedRowOnOnePage(string style, int page, double y) {
        (int Page, double Y, string Text)[] lines = RenderColumnLayout("<style>.s{display:grid;grid-template-columns:150px 150px}"
            + ".s>*{display:grid;grid-row:span 2;grid-template-rows:subgrid}</style><div class='s'><section><div>" + ParallelRegionTable("A", 15)
            + "</div><p>left</p></section><section><div><p>top</p></div><div style='" + style + "'>" + ColumnLayoutLines("r", 3) + "</div></section></div>");

        Assert.Equal((page, y), Place(lines, "left"));
        Assert.Equal((page, y), Place(lines, "r0"));
    }

    /// <summary>Repeated groups first take the empty end of a shared row before they move the next one.</summary>
    [Fact]
    public void HtmlSubgrid_RepeatedHeadersUseTheEmptyEndOfASharedRow() {
        (int Page, double Y, string Text)[] lines = RenderColumnLayout("<style>.s{display:grid;grid-template-columns:150px 150px}"
            + ".s>*{display:grid;grid-row:span 2;grid-template-rows:subgrid}</style><div class='s'><section><div>" + ParallelRegionTable("A", 10)
            + "</div><p>left</p></section><section><div>" + ColumnLayoutLines("b", 15) + "</div><p>right</p></section></div>");

        Assert.Equal((1, 100D), Place(lines, "left"));
        Assert.Equal((1, 100D), Place(lines, "right"));
    }

    [Theory]
    [InlineData("@page:first{margin:0 50px}", "")]
    [InlineData("@page:left{margin-left:40px}@page:right{margin-right:40px}", "")]
    [InlineData("@page:first{margin:0 50px}", "body{display:flow-root}")]
    public void HtmlRows_ContinueOnPagesOfAnotherWidth(string pages, string body) {
        (int Page, double Y, string Text)[] lines = RenderColumnLayout("<style>" + pages + body + "</style><main><p>Intro</p><div class='f'><div>"
            + ParallelRegionTable("A", 10) + "</div><div><div class='c'>" + ColumnLayoutLines("b", 24) + "</div></div></div><p>End</p></main>");

        Assert.Equal(2, lines.Count(line => line.Text == "AH"));
        Assert.Single(lines, line => line.Text == "Intro");
        Assert.Equal((0, 20D), Place(lines, "b9"));
        Assert.Equal((1, 0D), Place(lines, "b18"));
        Assert.Equal((1, 120D), Place(lines, "End"));
    }

    private static string ColumnLayoutLines(string name, int count) => string.Concat(Enumerable.Range(0, count).Select(index => "<p>" + name + index + "</p>"));

    private static (int Page, double Y) Place((int Page, double Y, string Text)[] lines, string text) {
        (int page, double y, _) = Assert.Single(lines, line => line.Text == text);
        return (page, Math.Round(y, 2));
    }

    private static (int Page, double Y, string Text)[] RenderColumnLayout(string body) =>
        RenderFragments("<style>" + ColumnLayoutStyle + "</style>" + body).Select(line => (line.Page, line.Y, line.Text.Text)).ToArray();
}
