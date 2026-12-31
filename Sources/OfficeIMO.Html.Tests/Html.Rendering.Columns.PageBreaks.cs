using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // The lines of one page as "x: names", from left to right.
    private static string[] ColumnRows(HtmlRenderDocument rendered, int page) =>
        DescendantSpannerOwnedText(rendered.Pages[page - 1].Scene).GroupBy(text => Math.Round(text.X)).OrderBy(group => group.Key)
            .Select(group => group.Key + ": " + string.Join(" ", group.OrderBy(text => text.Y).Select(text => text.Text.Trim()))).ToArray();

    private static string Names(int from, int to, string name = "L") => string.Join(" ", BalancedNames(from, to, name));

    [Theory]
    [InlineData("break-before:page", "column-fill:auto", 2)]
    [InlineData("break-before:page", "", 2)]
    [InlineData("break-before:right", "", 3)]
    public void HtmlColumns_ContinueOnAnotherPageAfterAPageBreakInTheirContent(string style, string fill, int page) {
        HtmlRenderDocument rendered = RenderBalancedPages("", "<div class='c' style='" + fill + "'>" + BalancedLines(2, "A")
            + "<p style='" + style + "'>BREAK</p>" + BalancedLines(3, "B") + "</div><p>AFTER</p>");

        Assert.Equal(page, rendered.Pages.Count);
        Assert.Equal(new[] { "20: A1 A2" }, ColumnRows(rendered, 1));
        Assert.Contains("BREAK B1", string.Join(" ", ColumnRows(rendered, page)));
        AssertColumnBreaksQualified(rendered);
    }

    [Theory]
    [InlineData("<div style='float:left;width:360px'>{0}</div>")]
    [InlineData("<div style='display:flex'><div style='width:360px'>{0}</div></div>")]
    [InlineData("<div style='display:grid;grid-template-columns:360px'>{0}</div>")]
    public void HtmlColumns_BreakInsideFloatsFlexAndGridItems(string container) {
        HtmlRenderDocument rendered = RenderBalancedPages("", string.Format(container, "<div class='c' style='column-fill:auto'>" + BalancedLines(2, "A")
            + "<p style='break-before:column'>COLUMN</p><p style='break-before:page'>PAGE</p>" + BalancedLines(11, "B") + "</div>"));

        Assert.Equal(new[] { "20: A1 A2", "210: COLUMN" }, ColumnRows(rendered, 1));
        Assert.Equal(new[] { "20: PAGE " + Names(1, 9, "B"), "210: B10 B11" }, ColumnRows(rendered, 2));
        AssertColumnBreaksQualified(rendered);
    }

    [Fact]
    public void HtmlColumns_KeepTheTopMarginOnlyAfterAForcedBreak() {
        HtmlRenderDocument rendered = RenderBalancedPages(".c{column-fill:auto;height:100px;columns:3}.c p{margin:20px 0}",
            "<div class='c'><p>A</p><p>B</p><p>MOVED</p><p style='break-before:column'>FORCED</p></div>");

        Assert.Equal(20D, DescendantSpannerText(rendered, "MOVED").LayoutY, 2);
        Assert.Equal(40D, DescendantSpannerText(rendered, "FORCED").LayoutY, 2);
    }

    [Fact]
    public void HtmlColumns_InAWrapperWithATopEdgeEndWhereTheirPageEnds() {
        HtmlRenderDocument rendered = RenderBalancedPages(".c{column-fill:auto}", "<p>TOP</p><div style='margin-top:30px;border-top:10px solid red;padding-top:20px'>"
            + "<div class='c'>" + BalancedLines(18) + "</div></div>");

        Assert.Equal(new[] { "20: TOP " + Names(1, 6), "210: " + Names(7, 12) }, ColumnRows(rendered, 1));
        Assert.Equal(new[] { "20: " + Names(13, 18) }, ColumnRows(rendered, 2));
    }

    [Fact]
    public void HtmlNestedColumns_ContinueAtTheTopOfEachColumnAroundThem() {
        HtmlRenderDocument rendered = RenderBalancedPages(".c{column-fill:auto}.n{columns:2;column-gap:10px}", "<div class='c'>" + BalancedLines(4, "A")
            + "<div class='n'>" + BalancedLines(38, "N") + "</div>" + BalancedLines(3, "B") + "</div><p>AFTER</p>");

        Assert.Equal(new[] { "20: " + Names(1, 4, "A") + " " + Names(1, 6, "N"), "110: " + Names(7, 12, "N"),
            "210: " + Names(13, 22, "N"), "300: " + Names(23, 32, "N") }, ColumnRows(rendered, 1));
        Assert.Equal(new[] { "20: " + Names(33, 35, "N") + " " + Names(1, 3, "B") + " AFTER", "110: " + Names(36, 38, "N") }, ColumnRows(rendered, 2));
        AssertColumnBreaksQualified(rendered);
    }

    [Theory]
    [InlineData("column", 1)]
    [InlineData("page", 2)]
    public void HtmlNestedColumns_HonourTheirOwnBreaks(string target, int page) {
        HtmlRenderDocument rendered = RenderBalancedPages(".c{column-fill:auto}.n{columns:2;column-gap:10px}", "<div class='c'>" + BalancedLines(2, "A")
            + "<div class='n'>" + BalancedLines(3, "N") + "<p style='break-before:" + target + "'>BREAK</p>" + BalancedLines(2, "M") + "</div></div>");

        HtmlRenderText moved = DescendantSpannerText(rendered, "BREAK");
        Assert.Equal(page, DescendantSpannerTextPage(rendered, "BREAK").PageNumber);
        Assert.Equal(target == "column" ? 110D : 20D, moved.X, 2);
        Assert.Equal(target == "column" ? 60D : 20D, moved.Y, 2);
        AssertColumnBreaksQualified(rendered);
    }

    [Fact]
    public void HtmlNestedColumns_ThatDoNotSettleKeepAllTextWithinTheOperationLimit() {
        string body = "<div class='c'>" + string.Concat(Enumerable.Range(1, 40).Select(set => BalancedLines(2, "A" + set + "-") + "<div class='n'>"
            + BalancedLines(7, "N" + set + "-") + (set % 9 == 0 ? "<p style='break-before:page'>P" + set + "</p>" : "") + "</div>")) + "</div>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>@page{size:400px 240px;margin:20px}p{margin:0;font:14px/20px Arial}.c{columns:2}.n{columns:2}</style>" + body,
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, MaxLayoutOperations = 100000 });

        string[] texts = rendered.Pages.SelectMany(page => DescendantSpannerOwnedText(page.Scene)).Select(text => text.Text.Trim()).ToArray();
        Assert.Equal(364, texts.Length);
        Assert.Equal(364, texts.Distinct().Count());
        Assert.Contains(rendered.NativeDiagnostics, diagnostic => diagnostic.Detail == "nested columns");
    }

    [Fact]
    public void HtmlColumns_OfHundredsOfBlocksInOneWrapperAllFillTheirPages() {
        HtmlRenderDocument rendered = RenderBalancedPages("", "<div>" + string.Concat(Enumerable.Range(1, 300).Select(block =>
            "<div class='c'>" + BalancedLines(22, "B" + block + "-") + "</div>")) + "</div>", maxPages: 400);

        Assert.Equal(Enumerable.Range(1, 300).SelectMany(block => BalancedNames(1, 22, "B" + block + "-")),
            rendered.Pages.SelectMany(page => DescendantSpannerOwnedText(page.Scene)).Select(text => text.Text.Trim()));
        Assert.Equal(330, rendered.Pages.Count);
        AssertColumnBreaksQualified(rendered);
    }

    [Fact]
    public void HtmlColumns_ClipABoxAroundASpanningHeadingWithTheShapeOfTheWholeBox() {
        // The heading divides the 160px high box after 80px. The bottom half of the box is half as wide.
        HtmlRenderDocument rendered = RenderBalancedPages("h2{column-span:all;background:red}.b{background:blue;clip-path:polygon(0 0,100% 0,100% 50%,50% 50%,50% 100%,0 100%)}",
            "<div class='c'><div class='b'>" + BalancedLines(4, "A") + "<h2>HEAD</h2>" + BalancedLines(4, "B") + "</div></div>");

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(Assert.Single(rendered.Pages).CreateDrawing());
        foreach (int x in new[] { 180, 370 }) {
            Assert.Equal(OfficeColor.Blue, raster.GetPixel(x, 50));
            Assert.Equal(OfficeColor.White, raster.GetPixel(x, 90));
        }
        foreach (int x in new[] { 90, 280 }) Assert.Equal(OfficeColor.Blue, raster.GetPixel(x, 90));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(370, 70));
        AssertColumnBreaksQualified(rendered);
    }
}
