using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // Each of these documents stopped at the default operation limit when a page end repeated work for the whole document.
    [Theory]
    [InlineData("<div style='border:1px solid;padding:4px'>", "<div style='min-height:40px'>ITEM-{0}</div>", "</div>")]
    [InlineData("<div style='border:1px solid'><div style='padding:4px'>", "<div style='min-height:40px'>ITEM-{0}</div>", "</div></div>")]
    [InlineData("<div>", "<h4 style='break-after:avoid'>HEAD</h4><div style='min-height:40px'>ITEM-{0}</div>", "</div>")]
    [InlineData("<div>", "<div style='min-height:40px;break-inside:avoid'><p>ITEM-{0}</p><p>TEXT</p></div>", "</div>")]
    [InlineData("<div style='display:grid;gap:4px'>", "<div>ITEM-{0}</div>", "</div>")]
    [InlineData("<div style='display:grid;grid-template-columns:repeat(3,1fr);grid-auto-flow:dense'>", "<div>ITEM-{0}</div>", "</div>")]
    [InlineData("<div>", "<div style='float:left;width:30%'>ITEM-{0}</div>", "</div>")]
    [InlineData("<div><div style='float:left;width:150px;height:50000px'></div>", "<div style='float:left;width:25%'>ITEM-{0}</div>", "</div>")]
    [InlineData("<div>", "<div><div style='float:left;width:30%'>ITEM-{0}</div><div style='clear:both'></div></div>", "</div>")]
    [InlineData("<div>", "<div style='float:left;width:80px;height:10px'></div><p>ITEM-{0}</p>", "</div>")]
    [InlineData("<div>", "<table><thead><tr><th>HEAD</th></tr></thead><tr><td>ITEM-{0}</td></tr></table>", "</div>")]
    [InlineData("<div>", "<table><tr><td>ITEM-{0}</td></tr><tfoot><tr><td>FOOT</td></tr></tfoot></table>", "</div>")]
    public void HtmlManySizedBlocks_RenderWithinTheDefaultLimits(string before, string item, string after) {
        const int count = 2500;
        string html = "<style>body,h4,p{margin:0}</style>" + before
            + string.Concat(Enumerable.Range(0, count).Select(index => string.Format(item, index))) + after;

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(Enumerable.Range(0, count).Select(index => "ITEM-" + index), SizedBlockItems(rendered));
    }

    [Fact]
    public void HtmlManySizedBlocks_KeepEveryParagraphOfLongColumnsWithinTheDefaultLimits() {
        const int count = 4000;
        string words = string.Concat(Enumerable.Repeat(" lorem ipsum dolor sit amet", 8));
        string html = "<div style='columns:2'>"
            + string.Concat(Enumerable.Range(0, count).Select(index => "<p>ITEM-" + index + words + "</p>")) + "</div>";

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(Enumerable.Range(0, count),
            SizedBlockItems(rendered).Select(text => int.Parse(text.Substring(5).Split(' ')[0])).OrderBy(index => index));
    }

    [Fact]
    public void HtmlManySizedBlocks_KeepTextBeforeABlockThatMovesToTheNextPage() {
        // Text is laid out when the block after it is reached, so moving that block starts the box again.
        string html = FixedHeightOverflowSource("<section style='padding:1px'>ITEM-0"
            + "<div style='min-height:90px;break-inside:avoid'>ITEM-1</div>ITEM-2<div style='min-height:70px'>ITEM-3</div></section>");

        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, FixedHeightOverflowOptions());

        Assert.Equal(new[] { "ITEM-0", "ITEM-1", "ITEM-2", "ITEM-3" }, SizedBlockItems(rendered));
        AssertFixedHeightOverflowPlacement(rendered, "ITEM-0", 1, 1D);
        AssertFixedHeightOverflowPlacement(rendered, "ITEM-1", 2, 0D);
        AssertFixedHeightOverflowPlacement(rendered, "ITEM-2", 3, 0D);
        AssertFixedHeightOverflowPlacement(rendered, "ITEM-3", 3, 20D);
    }

    private static IEnumerable<string> SizedBlockItems(HtmlRenderDocument rendered) => rendered.Pages
        .SelectMany(page => DescendantSpannerOwnedText(page.Scene))
        .Select(text => text.Text.Trim()).Where(text => text.StartsWith("ITEM-", StringComparison.Ordinal));
}
