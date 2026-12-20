using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlColumns_ShortFloatDoesNotCreateAnInteriorOrphanBreak() {
        const string html = "<style>body{margin:0}section{width:128px;height:80px;columns:2;column-gap:8px;"
            + "column-fill:auto;line-height:20px;orphans:3;widows:1;background:red}</style>"
            + "<section><article style='background:blue'><div style='height:20px'></div><br>"
            + "<div style='float:left;width:100%;height:20px;background:blue'></div>&nbsp;<br><br></article></section>";
        var page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous, ViewportWidth = 160D, ViewportHeight = 160D,
            Margins = HtmlRenderMargins.All(0D)
        }).Pages);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(30, 75));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(98, 75));
    }

    [Fact]
    public void HtmlColumns_ReversedBottomRowBreakAfterMovesOnlyFollowingContent() {
        const string html = "<style>body{margin:0}section{width:120px;height:70px;columns:2;column-gap:0;"
            + "column-fill:auto}article{display:flex;flex-wrap:wrap-reverse;row-gap:6px}div{width:60px;height:20px}</style>"
            + "<section><article><div style='background:red;break-after:column'></div>"
            + "<div style='background:blue'></div></article><div style='background:green'></div></section>";
        var page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous, ViewportWidth = 160D, ViewportHeight = 120D,
            Margins = HtmlRenderMargins.All(0D)
        }).Pages);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(30, 10));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(30, 36));
        Assert.Equal(OfficeColor.Green, raster.GetPixel(90, 10));
    }

    [Theory]
    [InlineData("display:flex;flex-wrap:wrap-reverse;row-gap:6px", "<div style='background:red;break-before:column'></div><div style='background:blue'></div>")]
    [InlineData("display:flex;flex-wrap:wrap-reverse;row-gap:6px", "<div style='background:red'></div><div style='background:blue;break-after:column'></div>")]
    [InlineData("display:grid;grid-template-rows:20px 60px", "<div style='background:blue;break-after:avoid'></div><div style='background:red;break-before:column'></div>")]
    [InlineData("display:grid;grid-template-rows:20px 60px", "<div style='background:blue'></div><div style='background:red;display:grid'><span style='break-before:column'></span></div>")]
    public void HtmlColumns_ForcedRowBoundaryAdvancesOnceInPhysicalOrder(string layout, string items) {
        string html = "<style>body{margin:0}section{width:120px;height:70px;columns:2;column-gap:0;"
            + "column-fill:auto}article{" + layout + "}div{width:60px;height:20px}</style>"
            + "<section><article>" + items + "</article></section>";
        var page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous, ViewportWidth = 200D, ViewportHeight = 120D,
            Margins = HtmlRenderMargins.All(0D)
        }).Pages);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(30, 10));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(90, 10));
        Assert.NotEqual(OfficeColor.Red, raster.GetPixel(30, 32));
    }

    [Fact]
    public void HtmlColumns_AdjacentFlexLineBreaksShareOneBoundaryAcrossAGap() {
        const string html = "<style>body{margin:0}section{width:120px;height:80px;columns:2;column-gap:0;"
            + "column-fill:auto}article{display:flex;flex-wrap:wrap;row-gap:6px}"
            + "div{width:60px;height:20px;break-before:column;break-after:column}</style>"
            + "<section><article><div style='background:blue'></div><div style='background:red'></div></article></section>";
        var page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous, ViewportWidth = 200D, ViewportHeight = 120D,
            Margins = HtmlRenderMargins.All(0D)
        }).Pages);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(30, 10));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(90, 10));
    }

    [Theory]
    [InlineData("<div style='height:120px;background:blue'></div>")]
    [InlineData("<div style='position:relative'><div style='position:absolute;top:0;width:100%;height:120px;background:blue'></div></div>")]
    [InlineData("<div style='position:relative;height:90px'><div style='position:absolute;top:0;width:100%;height:120px;background:blue'></div></div>")]
    public void HtmlColumns_EmptyBlockContinuesAcrossFixedHeightColumns(string content) {
        string html = "<style>body{margin:0}section{width:128px;height:60px;columns:2;column-gap:8px;"
            + "column-fill:auto;background:red}</style><section>" + content + "</section>";
        var page = Assert.Single(HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous, ViewportWidth = 160D, ViewportHeight = 160D,
            Margins = HtmlRenderMargins.All(0D)
        }).Pages);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(30, 55));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(64, 30));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(98, 55));
        Assert.NotEqual(OfficeColor.Blue, raster.GetPixel(30, 80));
    }

    [Theory]
    [InlineData(false, HtmlRenderIntentProfile.ScreenFullPage)]
    [InlineData(true, HtmlRenderIntentProfile.ScreenFullPage)]
    [InlineData(false, HtmlRenderIntentProfile.ScreenSnapshotPaged)]
    [InlineData(true, HtmlRenderIntentProfile.ScreenSnapshotPaged)]
    public void HtmlColumns_FragmentPaintOmitsRuleBesideASingleTerminalColumn(
        bool descendant, HtmlRenderIntentProfile profile) {
        string content = DescendantSpannerParagraphs("P", 4)
            + "<h2 class='spanner'>SPAN</h2>" + DescendantSpannerParagraphs("T", 6);
        HtmlRenderDocument rendered = RenderDescendantSpanners(
            descendant ? "<div>" + content + "</div>" : content, profile,
            extraCss: "#columns{column-rule:2px solid #0066cc}");

        AssertDescendantSpannerSourceOnce(rendered,
            "P1", "P2", "P3", "P4", "SPAN", "T1", "T2", "T3", "T4", "T5", "T6", "AFTER");
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(Assert.Single(rendered.Pages).CreateDrawing());
        // Edge N01 paints the balanced pair's rule, but none beside the final
        // single occupied column. The requested column count remains two.
        Assert.Equal(OfficeColor.FromRgb(0, 102, 204), raster.GetPixel(149, 10));
        Assert.Equal(OfficeColor.White, raster.GetPixel(149, 100));
        AssertColumnBreaksQualified(rendered);
    }

    [Theory]
    [InlineData(HtmlRenderIntentProfile.PrintPaged)]
    [InlineData(HtmlRenderIntentProfile.ScreenMediaPaged)]
    public void HtmlColumns_FragmentPaintKeepsRuleThroughASpannerKeepDeferral(HtmlRenderIntentProfile profile) {
        HtmlRenderDocument rendered = RenderDescendantSpanners("<div>"
            + DescendantSpannerParagraphs("P", 2)
            + "<div class='spanner' style='break-inside:avoid-page'>"
            + DescendantSpannerParagraphs("S", 3) + "</div>"
            + DescendantSpannerParagraphs("T", 8) + "</div>", profile,
            extraCss: "#columns{column-rule:2px solid #0066cc}", entry: "<p>E1</p><p>E2</p>");

        Assert.Equal(2, DescendantSpannerTextPage(rendered, "S1").PageNumber);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        // Edge N15 continues the preceding set's rule through the unused body
        // tail while the kept spanner starts on the next physical page.
        Assert.Equal(OfficeColor.FromRgb(0, 102, 204), raster.GetPixel(169, 100));
        AssertColumnBreaksQualified(rendered);
    }

    [Theory]
    [InlineData(false, HtmlRenderIntentProfile.PrintPaged)]
    [InlineData(true, HtmlRenderIntentProfile.PrintPaged)]
    [InlineData(false, HtmlRenderIntentProfile.ScreenMediaPaged)]
    [InlineData(true, HtmlRenderIntentProfile.ScreenMediaPaged)]
    public void HtmlColumns_FragmentPaintContinuesSliceBackdropAndSidesToPhysicalCut(
        bool emptyLeading, HtmlRenderIntentProfile profile) {
        string content = emptyLeading
            ? "<p>P1</p><p>P2</p><div id='wrapper'><h2 class='spanner'>SPAN</h2>"
                + DescendantSpannerParagraphs("T", 4) + "</div>"
            : "<div id='wrapper'>" + DescendantSpannerParagraphs("P", 4)
                + "<h2 class='spanner'>SPAN</h2>" + DescendantSpannerParagraphs("T", 6) + "</div>";
        string decoration = emptyLeading
            ? "margin-top:6px;border:2px solid #008833;padding-top:8px;background:#d9f0d9"
            : "margin-left:10%;width:80%;padding:8px 5%;border:2px solid #008833;background:#d9f0d9;box-decoration-break:slice";
        HtmlRenderDocument rendered = RenderDescendantSpanners(content, profile,
            extraCss: "#columns{column-rule:2px solid #0066cc}#wrapper{" + decoration + "}");

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        // Edge N04/N06 preserve source line cuts, but paint the continuing
        // ancestor through the remaining 10px/4px of this physical band.
        Assert.Equal(OfficeColor.FromRgb(217, 240, 217), raster.GetPixel(100, emptyLeading ? 118 : 115));
        Assert.Equal(OfficeColor.FromRgb(0, 136, 51), raster.GetPixel(emptyLeading ? 21 : 163, emptyLeading ? 118 : 115));
        Assert.Equal(emptyLeading ? 2 : 3, DescendantSpannerTextPage(rendered, "AFTER").PageNumber);
        AssertColumnBreaksQualified(rendered);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HtmlColumns_FragmentPaintFiniteOverflowHonorsOriginatingColumnReservations(bool note) {
        string first = note
            ? "<p>CALL<span style='float:footnote;float-reference:column;font:14px/20px Arial'>RESERVED</span></p>"
            : "<p>CALL</p><aside style='float:bottom;float-reference:column;height:20px'>RESERVED</aside>";
        HtmlRenderDocument rendered = RenderDescendantSpanners(first
            + "<div style='height:20px;overflow:visible'>" + DescendantSpannerParagraphs("C", 4) + "</div>",
            HtmlRenderIntentProfile.PrintPaged, extraCss: "#columns{height:100px}");

        HtmlRenderText reserved = DescendantSpannerText(rendered, "RESERVED");
        foreach (int index in Enumerable.Range(1, 4)) {
            HtmlRenderText text = DescendantSpannerText(rendered, "C" + index);
            Assert.Equal(1, DescendantSpannerTextPage(rendered, text.Text).PageNumber);
            if (text.X < 160D)
                Assert.True(text.Y + text.LineHeight <= reserved.Y + 0.001D,
                    "Finite overflow must stop before the existing note or bottom figure reservation.");
        }
        Assert.Equal(180D, DescendantSpannerText(rendered, note ? "C3" : "C4").X, 3);
        AssertColumnBreaksQualified(rendered);
    }
}
