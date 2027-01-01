using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private const string WideFirst = "@page{size:360px 300px}@page:first{size:500px 300px}";
    private const string NarrowFirst = "@page{size:500px 300px}@page:first{size:360px 300px}";
    private const string ShortFirst = "@page{size:400px 300px}@page:first{size:400px 200px}";

    /// <summary>Columns fill every page from the left with the width and height of that page.</summary>
    [Theory]
    [InlineData(WideFirst, "auto", "")]
    [InlineData(NarrowFirst, "balance", "")]
    [InlineData(ShortFirst, "balance", "")]
    [InlineData(ShortFirst, "auto", "")]
    [InlineData(NarrowFirst, "auto", "<div style='height:150px;break-inside:avoid'>Figure</div>")]
    public void HtmlColumns_FillPagesOfOtherSizesInOrder(string pages, string fill, string figure) {
        HtmlRenderDocument rendered = RenderChangingPages(pages, "<p>Intro</p><div style='columns:2;column-gap:20px;column-fill:" + fill + "'>"
            + ColumnLayoutLines("L", 30) + figure + string.Concat(Enumerable.Range(30, 30).Select(index => "<p>L" + index + "</p>")) + "</div>");
        var text = ChangingPageText(rendered);

        Assert.True(rendered.Pages.Count > 1);
        Assert.Equal(Enumerable.Range(0, 60).Select(index => "L" + index), text.Where(item => item.Value[0] == 'L')
            .OrderBy(item => item.Page).ThenBy(item => item.X).ThenBy(item => item.Y).Select(item => item.Value));
        foreach (var page in text.Where(item => item.Value[0] == 'L').GroupBy(item => item.Page))
            Assert.All(page, item => Assert.Contains(Math.Round(item.X, 1), new[] { 20D, 20D + (rendered.Pages[page.Key].Width - 40D + 20D) / 2D }));
        Assert.All(text, item => Assert.InRange(item.Y, 19D, rendered.Pages[item.Page].Height - 30D));
        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.PagePseudoGeometryPending);
    }

    /// <summary>The rest of a float or positioned box stays with its text when the next page has another size.</summary>
    [Theory]
    [InlineData(NarrowFirst, "<div style='float:right;width:60px'>", "</div>", "", true)]
    [InlineData(WideFirst, "<div style='float:right;width:60px'>", "</div>", "columns:2;overflow:hidden", true)]
    [InlineData(NarrowFirst, "<section style='position:relative'><div style='position:absolute;left:30px;top:20px'>", "</div><p>In</p></section>", "columns:2;column-fill:auto", true)]
    [InlineData(ShortFirst, "<section style='position:relative'><div style='position:absolute;left:30px;top:20px'>", "</div><p>In</p></section>", "columns:2;column-fill:auto", false)]
    public void HtmlColumns_KeepBoxesWholeOnPagesOfOtherSizes(string pages, string start, string end, string columns, bool changesWidth) {
        string box = start + ColumnLayoutLines("B", 40) + end;
        string lines = ColumnLayoutLines("L", 50);
        HtmlRenderDocument rendered = RenderChangingPages(pages, box.Contains("float", StringComparison.Ordinal)
            ? box + "<div style='" + columns + "'>" + lines + "</div>" : "<div style='" + columns + "'>" + box + lines + "</div>");
        var text = ChangingPageText(rendered);

        for (int index = 0; index < 40; index++) Assert.Single(text, item => item.Value == "B" + index);
        for (int index = 0; index < 50; index++) Assert.Single(text, item => item.Value == "L" + index);
        Assert.Equal(changesWidth, rendered.Diagnostics.Any(item => item.Code == HtmlRenderDiagnosticCodes.PagePseudoGeometryPending));
    }

    /// <summary>A box that ended on an earlier page is not painted again, and a later one keeps its distance from the start of its container.</summary>
    [Fact]
    public void HtmlColumns_PlaceBoxesOnceWhenThePageWidthChanges() {
        HtmlRenderDocument rendered = RenderChangingPages(NarrowFirst, "<div style='columns:2;column-gap:20px'><div style='position:relative'>"
            + "<b style='position:absolute;top:60px;left:60px'>Early</b><b style='position:absolute;top:600px;left:60px'>Late</b>"
            + ColumnLayoutLines("L", 20) + "<b style='position:absolute;margin-left:30px'>Static</b>"
            + string.Concat(Enumerable.Range(20, 30).Select(index => "<p>L" + index + "</p>")) + "</div></div>");
        var text = ChangingPageText(rendered);

        void AssertBeside(string value, string line, int page) {
            var box = Assert.Single(text, item => item.Value == value);
            var beside = Assert.Single(text, item => item.Value == line);
            Assert.Equal(page, box.Page);
            Assert.Equal((beside.Page, beside.Y), (box.Page, box.Y));
        }
        AssertBeside("Early", "L3", 0);
        AssertBeside("Static", "L20", 0);
        AssertBeside("Late", "L30", 1);
        Assert.DoesNotContain(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.PagePseudoGeometryPending);
    }

    /// <summary>A positioned box in columns repeats its table headers, keeps fitting content together and follows its column and page breaks.</summary>
    [Theory]
    [InlineData("column-fill:auto")]
    [InlineData("column-fill:balance")]
    [InlineData("column-fill:auto;height:100px")]
    public void HtmlColumnBoxes_RepeatHeadersAndFollowBreaks(string columns) {
        var text = ChangingPageText(RenderChangingPages("@page{size:400px 140px}", "<div style='columns:2;column-gap:20px;" + columns
            + "'><div style='position:relative;height:100px'><div style='position:absolute;top:0;left:30px'>" + ParallelRegionTable("R", 6)
            + "</div></div><p>After</p></div>"));

        Assert.Equal(new[] { "RH", "R0", "R1", "R2", "R3", "RH", "R4", "R5" }, text.Where(item => item.Value[0] == 'R')
            .OrderBy(item => item.X).ThenBy(item => item.Y).Select(item => item.Value));
        Assert.Equal(2, text.Where(item => item.Value == "RH").Select(item => item.X).Distinct().Count());
    }

    [Theory]
    [InlineData("break-before:column", 0, 210D)]
    [InlineData("break-before:page", 1, 20D)]
    public void HtmlColumnBoxes_FollowTheirBreaks(string rule, int page, double x) {
        var text = ChangingPageText(RenderChangingPages("@page{size:400px 200px}", "<div style='columns:2;column-gap:20px;column-fill:auto'><div style='position:relative'>"
            + "<div style='position:absolute;top:0;left:0;width:60px'><p>B0</p><p style='" + rule + "'>B1</p></div>"
            + "<p style='margin-left:80px'>Beside</p></div><p style='margin-left:80px'>After</p></div>"));

        var moved = Assert.Single(text, item => item.Value == "B1");
        Assert.Equal((page, x), (moved.Page, Math.Round(moved.X, 1)));
        // The text around the box stays where it was.
        Assert.Equal((0, 100D), Assert.Single(text.Where(item => item.Value == "After").Select(item => (item.Page, Math.Round(item.X, 1)))));
    }

    /// <summary>Columns of a box that lie beside the page are not printed, and the document says so.</summary>
    [Fact]
    public void HtmlColumnBoxes_ReportColumnsBesideThePage() {
        HtmlRenderDocument rendered = RenderChangingPages("@page{size:400px 300px}", "<div style='columns:2;column-gap:20px;height:60px'>"
            + "<div style='position:relative'><div style='position:absolute;top:0'>" + ColumnLayoutLines("B", 20) + "</div><p>L</p></div></div>");

        Assert.Equal(400D, Assert.Single(rendered.Pages).Width, 1);
        Assert.Contains(rendered.Diagnostics, item => item.Code == HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported);
    }

    private static HtmlRenderDocument RenderChangingPages(string pages, string body) => HtmlRenderTestDriver.Render(
        "<!DOCTYPE html><style>@page{margin:20px}" + pages + "body,p{margin:0;font:10px/20px Arial;orphans:1;widows:1}table{border-spacing:0}td,th{padding:0;height:20px;text-align:left}</style>"
        + body, new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

    private static IReadOnlyList<(int Page, double X, double Y, string Value)> ChangingPageText(HtmlRenderDocument rendered) =>
        rendered.Pages.SelectMany((page, index) => EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderText>()
            .Select(text => (index, text.X, text.Y, text.Text))).ToArray();
}
