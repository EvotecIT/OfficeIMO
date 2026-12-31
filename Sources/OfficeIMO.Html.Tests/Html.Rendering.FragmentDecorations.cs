using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Borders, backgrounds and clip paths of boxes that pages and columns divide.</summary>
public sealed partial class HtmlRenderingTests {
    private const string DividedBoxLines = "<p></p><p></p><p></p><p></p><p></p><p></p><p></p><p></p>";

    // Pages of 200 by 100 without margins, and paragraphs of 20 pixels.
    private static IReadOnlyList<OfficeRasterImage> RenderDividedBox(string css, string body) {
        HtmlRenderDocument document = HtmlRenderTestDriver.Render("<style>@page{size:200px 100px;margin:0}body{margin:0}"
            + "p{margin:0;height:20px}#box{border:5px solid red;padding:5px;background:lime}" + css + "</style>" + body, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0D)
        });
        Assert.False(document.HasLoss);
        Assert.DoesNotContain(document.Pages.SelectMany(page => page.Scene), visual => visual is HtmlRenderLayoutBox);
        return document.Pages.Select(page => OfficeDrawingRasterRenderer.Render(page.CreateDrawing())).ToArray();
    }

    [Fact]
    public void HtmlPages_ClonedBoxHasItsOwnBordersAndPaddingOnEveryPage() {
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("#box{box-decoration-break:clone}", "<div id='box'>" + DividedBoxLines + "</div>");

        // Four lines of 20 fit beside two edges of 10, so each page has a complete box of 100.
        Assert.Equal(2, pages.Count);
        foreach (OfficeRasterImage page in pages) {
            Assert.Equal(OfficeColor.Red, page.GetPixel(100, 2));
            Assert.Equal(OfficeColor.Lime, page.GetPixel(100, 7));
            Assert.Equal(OfficeColor.Red, page.GetPixel(100, 97));
        }
    }

    [Fact]
    public void HtmlPages_SlicedBoxOpensOnTheFirstPageAndClosesOnTheLast() {
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("", "<div id='box'>" + DividedBoxLines + "</div>");

        Assert.Equal(2, pages.Count);
        Assert.Equal(OfficeColor.Red, pages[0].GetPixel(100, 2));
        Assert.Equal(OfficeColor.Lime, pages[0].GetPixel(100, 97));
        Assert.Equal(OfficeColor.Red, pages[0].GetPixel(2, 97));
        Assert.Equal(OfficeColor.Lime, pages[1].GetPixel(100, 2));
        Assert.Equal(OfficeColor.Red, pages[1].GetPixel(100, 87));
    }

    [Fact]
    public void HtmlPages_NestedClonedBoxesRepeatBothEdgesInOrder() {
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("#box,#inner{box-decoration-break:clone}#inner{border:5px solid blue}",
            "<div id='box'><div id='inner'>" + DividedBoxLines + "</div></div>");

        Assert.True(pages.Count >= 3);
        Assert.Equal(OfficeColor.Red, pages[1].GetPixel(100, 2));
        Assert.Equal(OfficeColor.Blue, pages[1].GetPixel(100, 12));
        Assert.Equal(OfficeColor.Blue, pages[1].GetPixel(100, 87));
        Assert.Equal(OfficeColor.Red, pages[1].GetPixel(100, 97));
    }

    [Theory]
    [InlineData("slice")]
    [InlineData("clone")]
    public void HtmlPages_BoxContinuesBesideTheRepeatedHeaderOfItsTable(string decoration) {
        string rows = string.Concat(Enumerable.Repeat("<tr><td></td></tr>", 9));
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("#box{box-decoration-break:" + decoration + "}"
            + "table{border-collapse:separate;border-spacing:0;width:100px}td,th{height:20px;padding:0}th{background:blue}",
            "<div id='box'><table><thead><tr><th></th></tr></thead><tbody>" + rows + "</tbody></table></div>");

        Assert.True(pages.Count >= 3);
        int header = decoration == "clone" ? 20 : 10;
        Assert.Equal(OfficeColor.Blue, pages[1].GetPixel(50, header));
        Assert.Equal(OfficeColor.Red, pages[1].GetPixel(2, header));
        Assert.Equal(OfficeColor.Lime, pages[1].GetPixel(150, header));
        Assert.Equal(OfficeColor.Red, pages[1].GetPixel(197, header));
        Assert.Equal(decoration == "clone" ? OfficeColor.Red : OfficeColor.Lime, pages[1].GetPixel(150, 2));
        // The box closes below the last row.
        OfficeRasterImage last = pages[pages.Count - 1];
        Assert.Contains(Enumerable.Range(20, 80), y => last.GetPixel(150, y) == OfficeColor.Red);
    }

    [Theory]
    [InlineData(HtmlRenderMode.Paged)]
    [InlineData(HtmlRenderMode.Continuous)]
    public void HtmlColumns_ClonedBoxHasItsOwnBordersInEveryColumn(HtmlRenderMode mode) {
        HtmlRenderDocument document = HtmlRenderTestDriver.Render("<style>@page{size:200px 200px;margin:0}body{margin:0}p{margin:0;height:20px}"
            + "section{width:200px;height:100px;columns:2;column-gap:0;column-fill:auto}"
            + "#box{border:5px solid red;padding:5px;background:lime;box-decoration-break:clone}</style>"
            + "<section><div id='box'>" + DividedBoxLines + "</div></section>", new HtmlRenderOptions {
            Mode = mode, ViewportWidth = 200D, ViewportHeight = 200D, Margins = HtmlRenderMargins.All(0D)
        });

        Assert.False(document.HasLoss);
        OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(Assert.Single(document.Pages).CreateDrawing());
        foreach (int x in new[] { 50, 150 }) {
            Assert.Equal(OfficeColor.Red, page.GetPixel(x, 2));
            Assert.Equal(OfficeColor.Lime, page.GetPixel(x, 50));
            Assert.Equal(OfficeColor.Red, page.GetPixel(x, 97));
        }
    }

    [Theory]
    [InlineData("slice", false)]
    [InlineData("clone", true)]
    public void HtmlPages_ClipPathAppliesToTheWholeBoxOrToEachClonedPart(string decoration, bool clipsEachPart) {
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("#box{clip-path:inset(20px 0 20px 0);box-decoration-break:" + decoration + "}",
            "<div id='box'>" + DividedBoxLines + "</div>");

        Assert.Equal(2, pages.Count);
        Assert.NotEqual(OfficeColor.Lime, pages[0].GetPixel(100, 15));
        Assert.Equal(OfficeColor.Lime, pages[0].GetPixel(100, 50));
        Assert.Equal(!clipsEachPart, pages[0].GetPixel(100, 90) == OfficeColor.Lime);
        Assert.Equal(!clipsEachPart, pages[1].GetPixel(100, 15) == OfficeColor.Lime);
        Assert.Equal(OfficeColor.Lime, pages[1].GetPixel(100, 50));
    }

    [Fact]
    public void HtmlPages_ClonedClipPathShowsPartsOutsideTheShapeOfTheWholeBox() {
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("#box{clip-path:inset(40% 0);border:0;padding:0;box-decoration-break:clone}",
            "<div id='box'>" + DividedBoxLines + DividedBoxLines + DividedBoxLines + "<p></p></div>");

        Assert.Equal(5, pages.Count);
        foreach (OfficeRasterImage page in pages) {
            Assert.NotEqual(OfficeColor.Lime, page.GetPixel(100, 30));
            Assert.Equal(OfficeColor.Lime, page.GetPixel(100, 50));
            Assert.NotEqual(OfficeColor.Lime, page.GetPixel(100, 70));
        }
    }

    [Fact]
    public void HtmlPages_ClonedEdgesWithoutRoomDoNotCoverContent() {
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("#box{box-decoration-break:clone}#box div{height:90px;background:blue;break-inside:avoid}",
            "<div id='box'><div></div><div></div></div>");

        // A block of 90 fits beside one edge of 10, not beside two.
        Assert.Equal(2, pages.Count);
        Assert.Equal(OfficeColor.Red, pages[0].GetPixel(100, 2));
        Assert.Equal(OfficeColor.Blue, pages[0].GetPixel(100, 97));
        Assert.Equal(OfficeColor.Blue, pages[1].GetPixel(100, 2));
        Assert.Equal(OfficeColor.Red, pages[1].GetPixel(100, 97));
    }

    [Fact]
    public void HtmlColumns_ClonedEdgesWithoutRoomForContentAreLeftOut() {
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("section{height:60px;columns:2;column-gap:0;column-fill:auto}"
            + "#box{border-width:16px 5px;box-decoration-break:clone}#box div{height:25px;background:blue;break-inside:avoid}",
            "<section><div id='box'><div></div><div></div></div></section>");

        // The edges of 21 above and below leave 18 of the column, less than one block.
        OfficeRasterImage page = Assert.Single(pages);
        Assert.Equal(OfficeColor.Red, page.GetPixel(50, 8));
        Assert.Equal(OfficeColor.Blue, page.GetPixel(50, 35));
        Assert.Equal(OfficeColor.Blue, page.GetPixel(150, 10));
        Assert.Equal(OfficeColor.Red, page.GetPixel(150, 40));
    }

    [Fact]
    public void HtmlPages_ClonedItemsInOneGridCellShareTheRoomForTheirEdges() {
        const string item = "<div class='item'>" + DividedBoxLines + "</div>";
        IReadOnlyList<OfficeRasterImage> pages = RenderDividedBox("main{display:grid}.item{grid-area:1/1;border:10px solid red;box-decoration-break:clone}",
            "<main>" + item + item + "</main>");

        Assert.Equal(2, pages.Count);
    }

    [Fact]
    public void HtmlPages_ClonedPartReportsWhatOnlyItsOwnPaintCannotShow() {
        // The whole box uses every tile of the limit, so the repeated paint of its parts exceeds it.
        Assert.Empty(TileLimits("slice"));
        Assert.Single(TileLimits("clone"));

        static IEnumerable<OfficeDiagnostic> TileLimits(string decoration) => HtmlRenderTestDriver.Render("<style>@page{size:100px 100px;margin:0}"
            + "body{margin:0}div{height:200px;box-decoration-break:" + decoration + ";background:linear-gradient(red,blue) 0 0/10px 10px}</style><div></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0D), MaxBackgroundImageTiles = 200 })
            .Diagnostics.Where(diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.BackgroundImageTileLimitExceeded);
    }
}
