using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // Ten lines fit on a page of these documents.
    private static HtmlRenderDocument RenderBalancedPages(string css, string body, int maxPages = 100) => HtmlRenderTestDriver.Render(
        "<style>@page{size:400px 240px;margin:20px}body,p,h2,ol{margin:0;padding:0;font:14px/20px Arial}p{orphans:1;widows:1}"
        + ".c{columns:2;column-gap:20px}" + css + "</style>" + body, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, MaxPages = maxPages });

    private static string BalancedLines(int count, string name = "L") =>
        string.Concat(Enumerable.Range(1, count).Select(index => "<p>" + name + index + "</p>"));

    private static string[] BalancedColumn(HtmlRenderDocument rendered, int page, bool left) {
        HtmlRenderPage scene = rendered.Pages[page - 1];
        return DescendantSpannerOwnedText(scene.Scene).Where(text => text.X < scene.Width / 2D == left)
            .OrderBy(text => text.Y).Select(text => text.Text.Trim()).ToArray();
    }

    private static IEnumerable<string> BalancedNames(int from, int to, string name = "L") =>
        Enumerable.Range(from, to - from + 1).Select(index => name + index);

    [Fact]
    public void HtmlBalancedColumns_FillEachPageAndBalanceTheLast() {
        HtmlRenderDocument rendered = RenderBalancedPages("", "<div class='c'>" + BalancedLines(26) + "</div>");

        Assert.Equal(2, rendered.Pages.Count);
        Assert.Equal(BalancedNames(1, 10), BalancedColumn(rendered, 1, left: true));
        Assert.Equal(BalancedNames(11, 20), BalancedColumn(rendered, 1, left: false));
        Assert.Equal(BalancedNames(21, 23), BalancedColumn(rendered, 2, left: true));
        Assert.Equal(BalancedNames(24, 26), BalancedColumn(rendered, 2, left: false));
    }

    [Fact]
    public void HtmlBalancedColumns_ContinueAfterASpanningHeadingOnTheRestOfItsPage() {
        HtmlRenderDocument rendered = RenderBalancedPages("h2{column-span:all}",
            "<div class='c'>" + BalancedLines(8, "A") + "<h2>HEAD</h2>" + BalancedLines(14, "B") + "</div>");

        Assert.Equal(2, rendered.Pages.Count);
        Assert.Equal(BalancedNames(1, 4, "A").Append("HEAD").Concat(BalancedNames(1, 5, "B")), BalancedColumn(rendered, 1, left: true));
        Assert.Equal(BalancedNames(5, 8, "A").Concat(BalancedNames(6, 10, "B")), BalancedColumn(rendered, 1, left: false));
        Assert.Equal(BalancedNames(11, 12, "B"), BalancedColumn(rendered, 2, left: true));
        Assert.Equal(BalancedNames(13, 14, "B"), BalancedColumn(rendered, 2, left: false));
    }

    [Fact]
    public void HtmlBalancedColumns_OfManyBlocksInACenteredWrapperKeepTheirPlace() {
        // Later blocks are laid out again when an earlier one crosses a page.
        HtmlRenderDocument rendered = RenderBalancedPages("main{width:300px;margin:0 auto}", "<main>" + string.Concat(
            Enumerable.Range(1, 12).Select(block => "<p>T" + block + "</p><div class='c'>" + BalancedLines(26, "B" + block + "-") + "</div>")) + "</main>");

        string[] expected = Enumerable.Range(1, 12).SelectMany(block =>
            BalancedNames(1, 26, "B" + block + "-").Prepend("T" + block)).ToArray();
        HtmlRenderText[] texts = rendered.Pages.SelectMany(page => DescendantSpannerOwnedText(page.Scene)).ToArray();
        Assert.Equal(expected, texts.Select(text => text.Text.Trim()));
        Assert.All(rendered.Pages, page => Assert.NotEmpty(DescendantSpannerOwnedText(page.Scene)));
        Assert.All(texts, text => Assert.True(Math.Abs(text.X - 50D) < 0.01D || Math.Abs(text.X - 210D) < 0.01D, text.Text + " at " + text.X));
    }

    [Fact]
    public void HtmlBalancedColumns_DoNotReadThePageAfterTheirLast() {
        // The search for the height of the last page tries heights in which its only box does not fit.
        HtmlRenderDocument rendered = RenderBalancedPages(".c div{height:120px;break-inside:avoid}",
            "<div class='c'><div>L1</div><div>L2</div><div>L3</div></div>", maxPages: 2);

        Assert.Equal(new[] { "L1" }, BalancedColumn(rendered, 1, left: true));
        Assert.Equal(new[] { "L2" }, BalancedColumn(rendered, 1, left: false));
        Assert.Equal(new[] { "L3" }, BalancedColumn(rendered, 2, left: true));
    }

    [Theory]
    [InlineData("<div class='c'>{0}<div class='k'>{1}</div></div>", 17)]
    [InlineData("<div class='c'>{0}<h2>HEAD</h2><p>K1</p></div>", 19)]
    [InlineData("{0}<div class='c'><div class='k'>{1}</div></div>", 7)]
    public void HtmlBalancedColumns_MoveContentThatAvoidsAPageBreakToTheNextPage(string body, int lines) {
        HtmlRenderDocument rendered = RenderBalancedPages(".k{break-inside:avoid-page}h2{break-after:avoid-page}",
            string.Format(body, BalancedLines(lines), BalancedLines(7, "K")));

        Assert.All(DescendantSpannerOwnedText(rendered.Pages[0].Scene), text => Assert.StartsWith("L", text.Text.Trim()));
        Assert.Contains("K1", BalancedColumn(rendered, 2, left: true).Concat(BalancedColumn(rendered, 2, left: false)));
    }

    [Fact]
    public void HtmlBalancedColumns_KeepTheSizeOfTheirPageAfterANextPageWasTried() {
        const string css = "@page{size:400px 440px}@page:first{size:400px 240px}.c p{height:10vh;background:red}";
        string columns = string.Concat(Enumerable.Range(1, 30).Select(index => "<p>L" + index + "</p>"));

        double[] Heights(string style) => EnumerateRenderVisuals(RenderBalancedPages(css, "<p>TOP</p><div class='c' style='" + style + "'>" + columns
                + "</div><div style='height:390px;break-inside:avoid'>AFTER</div>").Pages[0].Scene)
            .OfType<HtmlRenderShape>().Where(shape => shape.Source == "p").Select(shape => Math.Round(shape.Height, 3)).Distinct().ToArray();

        Assert.NotEmpty(Heights(""));
        Assert.Equal(Heights(""), Heights("break-after:avoid"));
    }

    [Theory]
    [InlineData("inline-block")]
    [InlineData("inline")]
    public void HtmlGeneratedLabel_SharesTheLineOfTextThatABlockFollows(string display) {
        HtmlRenderDocument rendered = RenderBalancedPages("ol{list-style:none}li{padding-left:40px;text-indent:-40px}"
            + "li::before{content:'1.2';display:" + display + ";width:40px;text-indent:0}", "<ol><li>TEXT<ol><li>INNER</li></ol></li></ol>");

        HtmlRenderText[] texts = DescendantSpannerOwnedText(rendered.Pages[0].Scene).OrderBy(text => text.Y).ThenBy(text => text.X).ToArray();
        HtmlRenderText first = texts[0];
        HtmlRenderText body = Assert.Single(texts, text => text.Text.EndsWith("TEXT", StringComparison.Ordinal));
        Assert.StartsWith("1.2", first.Text);
        Assert.Equal(20D, first.X, 2);
        Assert.Equal(first.Y, body.Y, 2);
        if (display == "inline-block") Assert.Equal(60D, body.X, 2);
    }
}
