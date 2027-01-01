using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlPaged_FullViewportHeightFillsOnePageInsideTheMargins() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:400px 300px;margin:20px}body{margin:0}main{min-height:100vh;background:#ff0000}</style><main>Report</main>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        HtmlRenderPage page = Assert.Single(rendered.Pages);
        Assert.Equal(260D, Assert.Single(page.Visuals.OfType<HtmlRenderShape>(), shape => shape.Source == "main").Height, 3);
    }

    [Theory]
    [InlineData("currentColor", "#0000ff")]
    [InlineData("none currentcolor", "#0000ff")]
    public void HtmlBackground_ShorthandAcceptsColorKeywords(string background, string expected) {
        HtmlRenderDocument rendered = RenderGrid(
            "<div id='mark' style='width:8px;height:8px;color:#0000ff;background:" + background + "'></div>", 100D);
        Assert.Equal(OfficeColor.Parse(expected), FindGridShape(rendered, "div#mark").Shape.FillColor);
    }

    [Fact]
    public void HtmlGenerated_EmptyInlineBlockStandsOnTheBaselineLikeAnElement() {
        const string css = "<style>i,p::before{content:'';display:inline-block;width:8px;height:8px;background:#ff0000}p{margin:0;line-height:20px}</style>";
        double Bottom(string body) {
            HtmlRenderShape mark = Assert.Single(RenderGrid(css + body, 200D).Pages[0].Visuals.OfType<HtmlRenderShape>(), shape => shape.Width == 8D);
            return mark.Y + mark.Height;
        }
        Assert.Equal(Bottom("<div style='line-height:20px'><i></i>State</div>"), Bottom("<p>State</p>"), 3);
    }

    [Fact]
    public void HtmlTable_CaptionOutOfTheFlowTakesNoRoomAndStaysClipped() {
        HtmlRenderDocument rendered = RenderGrid("""
            <style>caption{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap}td{padding:0;background:#ff0000}</style>
            <table style="border-spacing:0"><caption>A caption much wider than its table</caption><tr><td id="cell">x</td></tr></table>
            """, 400D);
        HtmlRenderShape cell = FindGridShape(rendered, "td#cell");
        Assert.Equal(0D, cell.Y, 3);
        Assert.InRange(cell.Width, 1D, 30D);
        Assert.DoesNotContain(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text.Contains("caption"));
        Assert.DoesNotContain(EnumerateRenderVisuals(rendered.Pages[0].Visuals).OfType<HtmlRenderSemanticGroup>(),
            group => group.Role == HtmlRenderSemanticGroupRole.Caption);
    }

    [Theory]
    [InlineData("href='#icon'")]
    [InlineData("xlink:href='#icon'")]
    [InlineData("href='#nested'")]
    [InlineData("href=' #%69con '")]
    public void HtmlInlineSvg_UsesSymbolsOfAnotherDrawing(string reference) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<style>.sprite{display:none;color:#00ff00}.icon{width:24px;height:24px;color:#0000ff;fill:currentColor}</style>"
            + "<svg class='sprite'><symbol id='icon' viewBox='0 0 24 24'><rect width='24' height='24'></rect></symbol>"
            + "<symbol id='nested' viewBox='0 0 24 24'><use href='#icon'></use></symbol></svg>"
            + "<svg class='icon' viewBox='0 0 24 24'><use " + reference + "></use></svg>");
        OfficeDrawingShape shape = Assert.Single(EnumerateRenderVisuals(rendered.Pages.SelectMany(page => page.Visuals))
            .OfType<HtmlRenderDrawing>().SelectMany(visual => DrawingTestTraversal.Elements(visual.Drawing)).OfType<OfficeDrawingShape>());
        Assert.Equal(OfficeColor.Parse("#0000ff"), shape.Shape.FillColor);
    }

    [Theory]
    [InlineData(12, 0, 60D)]
    [InlineData(10, 20, 100D)]
    public void HtmlGrid_RowSubgridGapChangesWhatItsRowsNeed(int outerGap, int innerGap, double height) {
        HtmlRenderDocument rendered = RenderGrid($"""
            <div style="display:grid;gap:{outerGap}px;width:100px">
              <div id="tile" style="display:grid;grid-row:span 3;grid-template-rows:subgrid;row-gap:{innerGap}px;background:#eeeeee">
                <div style="height:20px"></div><div id="middle" style="height:30px;background:#ff0000"></div><div style="height:10px"></div>
              </div>
            </div>
            """, 120D);
        Assert.Equal(height, FindGridShape(rendered, "div#tile").Height, 3);
        Assert.Equal(20D + innerGap, FindGridShape(rendered, "div#middle").Y, 3);
    }

    [Theory]
    [InlineData("mailto:team@example.test", 0)]
    [InlineData("https://example.test/icon", 1)]
    public void HtmlInlineSvg_LinksInSharedSymbolsFollowTheLinkPolicy(string uri, int expected) {
        string html = "<svg style='display:none'><symbol id='icon' viewBox='0 0 24 24'><a href='" + uri + "'><rect width='24' height='24'></rect></a></symbol></svg>"
            + "<svg width='24' height='24'><use href='#icon'></use></svg>";
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html, new HtmlLoadOptions { UrlPolicy = HtmlUrlPolicy.CreateWebResourceProfile() });
        byte[] pdf = document.ToPdf(new HtmlPdfExportOptions { UrlPolicy = HtmlUrlPolicy.CreateWebResourceProfile() }).ToBytes();
        Assert.Equal(expected, PdfCore.PdfDocumentReadResult.Load(pdf).GetLinksByUri(uri).Count);
    }

    [Fact]
    public void HtmlInlineSvg_FindsSharedGradientsByEncodedReferences() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<svg style='display:none'><linearGradient id='ink'><stop stop-color='red'></stop><stop offset='1' stop-color='blue'></stop></linearGradient></svg>"
            + "<svg width='24' height='24'><rect width='24' height='24' fill='url( \"#%69nk\" )'></rect></svg>");
        OfficeDrawingShape shape = Assert.Single(EnumerateRenderVisuals(rendered.Pages.SelectMany(page => page.Visuals))
            .OfType<HtmlRenderDrawing>().SelectMany(visual => DrawingTestTraversal.Elements(visual.Drawing)).OfType<OfficeDrawingShape>());
        Assert.NotNull(shape.Shape.FillGradient);
    }

    [Fact]
    public void HtmlInlineSvg_SharedSymbolThatIsNotXmlLeavesTheLinkPolicyInPlace() {
        const string html = "<svg style='display:none'><symbol id='icon' q:tag='x'><rect width='9' height='9'></rect></symbol></svg>"
            + "<svg width='24' height='24'><a href='mailto:team@example.test'><rect width='9' height='9'></rect></a>"
            + "<a href='https://example.test/icon'><rect y='12' width='9' height='9'></rect></a><use href='#icon'></use></svg>";
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html, new HtmlLoadOptions { UrlPolicy = HtmlUrlPolicy.CreateWebResourceProfile() });
        PdfCore.PdfDocumentReadResult pdf = PdfCore.PdfDocumentReadResult.Load(
            document.ToPdf(new HtmlPdfExportOptions { UrlPolicy = HtmlUrlPolicy.CreateWebResourceProfile() }).ToBytes());
        Assert.Empty(pdf.GetLinksByUri("mailto:team@example.test"));
        Assert.Single(pdf.GetLinksByUri("https://example.test/icon"));
    }

    [Theory]
    [InlineData("font-size:32px", 32D)]
    [InlineData("font-size:2em", 20D)]
    [InlineData("", 10D)]
    public void HtmlInlineSvg_SharedTextKeepsItsOwnFontSize(string style, double expected) {
        OfficeDrawingText text = Assert.Single(InlineSvgTextRuns(
            "<svg style='display:none;font-size:50px'><symbol id='label'><text y='30' style='fill:red;" + style + "'>Shared</text></symbol></svg>"
            + "<svg width='200' height='40' style='font-size:10px'><use href='#label'></use></svg>"));
        Assert.Equal(expected, text.Font.Size, 3);
    }

    [Theory]
    [InlineData(1, false)]
    [InlineData(400, true)]
    public void HtmlInlineSvg_EachUseOfASharedSymbolCountsTowardsTheLimit(int uses, bool exceeds) {
        string html = "<svg style='display:none'><symbol id='icon'><path d='" + string.Concat(Enumerable.Repeat("M0 0L9 9", 10_000)) + "'></path></symbol></svg>"
            + string.Concat(Enumerable.Repeat("<svg width='9' height='9'><use href='#icon'></use></svg>", uses));
        var options = new HtmlRenderOptions { MaxLayoutOperations = 50_000 };
        if (!exceeds) Assert.Single(HtmlRenderTestDriver.Render(html, options).Pages);
        else Assert.Equal(nameof(HtmlRenderOptions.MaxLayoutOperations), Assert.Throws<OfficeLimitExceededException>(() => HtmlRenderTestDriver.Render(html, options)).LimitName);
    }

    [Fact]
    public void HtmlInlineSvg_SearchingLongTextForReferencesCountsTowardsTheLimit() {
        string html = "<svg width='9' height='9' aria-label='" + string.Concat(Enumerable.Repeat("url(", 100_000)) + ")'><rect width='9' height='9'></rect></svg>";
        Assert.Single(HtmlRenderTestDriver.Render(html).Pages);
        Assert.Equal(nameof(HtmlRenderOptions.MaxLayoutOperations), Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlRenderTestDriver.Render(html, new HtmlRenderOptions { MaxLayoutOperations = 1_000 })).LimitName);
    }

    [Fact]
    public void HtmlTable_WithoutRowsKeepsItsPositionedCaption() {
        const string next = "<p id='next' style='margin:0;background:red'>Next</p>";
        HtmlRenderDocument rendered = RenderGrid("<table style='position:relative'><caption style='position:absolute'>Visible caption</caption></table>" + next, 300D);
        Assert.Contains("Visible caption", rendered.Text, StringComparison.Ordinal);
        Assert.Equal(FindGridShape(RenderGrid("<table></table>" + next, 300D), "p#next").Y, FindGridShape(rendered, "p#next").Y, 3);
    }

    [Fact]
    public void HtmlPaged_RootLengthsFollowAViewportFontSizeInTheDefaultMode() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:400px 300px;margin:20px}html{font-size:10vw}body{margin:0}div{height:9px;background:red}</style><div id='rem' style='width:1rem'></div><div id='vw' style='width:10vw'></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        Assert.Equal(36D, FindGridShape(rendered, "div#vw").Width, 3);
        Assert.Equal(36D, FindGridShape(rendered, "div#rem").Width, 3);
    }

    [Theory]
    [InlineData("")]
    [InlineData("row-gap:12px")]
    public void HtmlGrid_InheritedRowGapCountsLikeAWrittenOneInNestedSubgrids(string gap) {
        HtmlRenderDocument rendered = RenderGrid($"""
            <div style="display:grid;row-gap:12px;width:100px">
              <div style="display:grid;grid-row:span 3;grid-template-rows:subgrid;{gap}">
                <div id="inner" style="display:grid;grid-row:span 3;grid-template-rows:subgrid;row-gap:20px;background:#eeeeee">
                  <div style="height:20px"></div><div style="height:30px"></div><div style="height:10px"></div>
                </div>
              </div>
            </div>
            """, 120D);
        Assert.Equal(100D, FindGridShape(rendered, "div#inner").Height, 3);
    }
}
