using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.TestSupport;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData("<div style='BOX;display:flex'>x</div>")]
    [InlineData("<div style='BOX;display:grid'>x</div>")]
    [InlineData("<section style='BOX;display:flex'>x</section>")]
    [InlineData("<div style='BOX;columns:2'>x</div>")]
    [InlineData("<table style='BOX;border-collapse:separate;border-spacing:0'><tr><td>x</td></tr></table>")]
    public void HiddenOverflow_KeepsTheBordersAndShadowOfTheBoxItself(string html) {
        OfficeRasterImage raster = RasterizeDetails(html.Replace("BOX",
            "margin:20px;width:100px;height:40px;box-sizing:border-box;border:4px solid blue;border-radius:6px;box-shadow:0 0 0 6px red;overflow:hidden"));

        // The border runs from 20 to 24 and the shadow from 14 to 20, both outside the clipped padding box.
        AssertPixel(raster, 22, 40, 0, 0, 255);
        AssertPixel(raster, 118, 40, 0, 0, 255);
        AssertPixel(raster, 16, 40, 255, 0, 0);
    }

    [Fact]
    public void InlineGeneratedContent_PaintsItsBoxAndKeepsItsSpacing() {
        const string style = "<style>b{font-weight:normal}b::before{content:'a';color:lime;background:blue;margin-left:10px;padding:0 8px;border-right:4px solid red;margin-right:20px}</style>";
        HtmlRenderDocument rendered = RenderFlex(style + "<div style='font:20px/20px Arial'><b>z</b></div>", 300D);
        double letter = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "a").X;
        double following = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "z").X;
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing(), background: OfficeColor.White);

        Assert.Equal(18D, letter, 2);
        AssertPixel(raster, 13, 10, 0, 0, 255);
        AssertPixel(raster, (int)Math.Round(following - 22D), 10, 255, 0, 0);
        AssertPixel(raster, (int)Math.Round(following - 10D), 10, 255, 255, 255);
    }

    [Fact]
    public void AutomaticGridColumns_TakeTheirTextWidthBeforeFractionsShareTheRest() {
        HtmlRenderDocument rendered = RenderFlex(
            "<div style='display:grid;grid-template-columns:auto 1fr;width:300px;font:10px Arial'><span>Timeout in seconds</span><span>value</span></div>", 300D);
        HtmlRenderText[] texts = rendered.Pages[0].Visuals.OfType<HtmlRenderText>().ToArray();
        HtmlRenderText value = Assert.Single(texts, text => text.Text == "value");

        Assert.Single(texts.Where(text => text != value).Select(text => text.Y).Distinct());
        Assert.InRange(value.X, 70D, 110D);
    }

    [Theory]
    [InlineData("<table><tr style='opacity:.5'><td>", 128)]
    [InlineData("<table><tbody style='opacity:.5'><tr><td>", 128)]
    [InlineData("<table><tr style='opacity:.5'><td style='opacity:.5'>", 191)]
    public void TableRowOpacity_FadesTheCellsOfTheRow(string open, int expected) {
        OfficeRasterImage raster = RasterizeDetails("<style>table{border-spacing:0}td{padding:0}div{width:40px;height:40px;background:black}</style>"
            + open + "<div></div></td></tr></table>");

        Assert.InRange((int)raster.GetPixel(20, 20).R, expected - 2, expected + 2);
    }

    [Fact]
    public void TableRowOpacity_FadesTheRowBackgroundTogetherWithItsCells() {
        OfficeRasterImage raster = RasterizeDetails("<table style='border-spacing:0'><tr style='opacity:.5;background:black'>"
            + "<td style='width:40px;height:40px;background:black'></td></tr></table>");

        Assert.InRange((int)raster.GetPixel(20, 20).R, 126, 130);
    }

    [Fact]
    public void GeneratedInlineImage_StandsInsideTheEdgesOfItsBox() {
        HtmlRenderDocument rendered = RenderFlex("<style>p{margin:0;font:10px Arial}p::before{padding:0 8px;background:#00f;content:url(\"data:image/svg+xml,"
            + "%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='10'%3E%3Crect width='10' height='10' fill='red'/%3E%3C/svg%3E\")}</style><p>Text</p>", 300D);

        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();
        Assert.Equal(26D, Assert.Single(visuals.OfType<HtmlRenderText>(), text => text.Text == "Text").X, 1);
        Assert.Equal(26D, Assert.Single(visuals.OfType<HtmlRenderShape>(), shape => shape.Shape.FillColor == OfficeColor.FromRgb(0, 0, 255)).Width, 1);
    }

    [Fact]
    public void GeneratedInlineBox_IsPaintedWithoutAnyContent() {
        HtmlRenderDocument rendered = RenderFlex("<style>p{margin:0;font:10px Arial}p::before{content:'';padding:0 8px;background:#00f}</style><p>Text</p>", 300D);

        Assert.Equal(16D, Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(),
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(0, 0, 255)).Width, 1);
    }

    [Fact]
    public void AutomaticGridColumns_LeaveFractionsRoomForTheirLongestWord() {
        HtmlRenderDocument rendered = RenderFlex("<div style='display:grid;grid-template-columns:auto 1fr 1fr;width:300px;font:10px Arial'>"
            + "<span>An automatic column with a long sentence that has to wrap at some point</span><span><b style='display:inline-block;width:120px'>wide</b></span><span>last</span></div>", 300D);

        HtmlRenderText[] texts = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().ToArray();
        Assert.True(Assert.Single(texts, text => text.Text == "last").X >= Assert.Single(texts, text => text.Text == "wide").X + 119.9D);
    }

    [Fact]
    public void GridItemsSpanningAutomaticAndFractionalColumns_StayInsideTheGrid() {
        HtmlRenderDocument rendered = RenderFlex("<div style='display:grid;grid-template-columns:auto 1fr;width:250px'>"
            + "<div style='grid-column:1/3;width:200px'>fixed</div><div style='grid-column:1/3;background:#00f'>stretched</div></div>", 300D);

        Assert.Equal(250D, Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(),
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(0, 0, 255)).Width, 1);
    }

    [Theory]
    [InlineData("content:'';padding:8px;vertical-align:20px", "Text", 20D)]
    [InlineData("content:'New';padding:8px;vertical-align:20px", "Text", 20D)]
    [InlineData("content:'New';padding:8px", "\u05E9\u05DC\u05D5\u05DD text", 0D)]
    public void GeneratedInlineBox_FollowsVerticalAlignmentAndReorderedText(string css, string text, double lift) {
        HtmlRenderDocument rendered = RenderFlex("<style>p{margin:40px 0 0;font:10px Arial}p::before{" + css + ";background:#00f}</style><p>" + text + "</p>", 300D);
        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();

        HtmlRenderShape box = Assert.Single(visuals.OfType<HtmlRenderShape>(), shape => shape.Shape.FillColor == OfficeColor.FromRgb(0, 0, 255));
        double textMiddle = visuals.OfType<HtmlRenderText>().Where(item => item.Text != "New").Select(item => item.Y + item.Height / 2D).First();
        Assert.InRange(textMiddle - lift - (box.Y + box.Height / 2D), -3D, 3D);
    }

    [Theory]
    [InlineData("<b style='grid-column:1/3'>A heading that is much longer than any label</b>", 40D)]
    [InlineData("<div style='grid-column:1/3;width:200px'>fixed</div>", 40D)]
    public void ItemsAcrossAnAutomaticAndAFractionalColumn_DoNotWidenTheAutomaticOne(string wide, double expected) {
        HtmlRenderDocument rendered = RenderFlex("<div style='display:grid;grid-template-columns:auto 1fr;width:300px;font:10px Arial'>" + wide
            + "<i style='display:block;width:40px'>label</i><span>value</span></div>", 400D);

        Assert.Equal(expected, Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), text => text.Text == "value").X, 1);
    }

    [Theory]
    [InlineData("auto minmax(min-content,1fr)", "<i>label</i><b style='grid-column:1/3'><u style='display:inline-block;width:400px'>x</u></b>", 400D)]
    [InlineData("min-content 1fr", "<i>label</i><b style='grid-column:1/3;width:400px'>x</b>", 400D)]
    [InlineData("auto 1fr 3fr", "<i></i><b style='grid-column:2/4;width:300px'>x</b><i></i><p id='mark'>x</p>", 100D)]
    [InlineData("auto 1fr 3fr", "<i></i><b style='grid-column:2/4;width:360px'>x</b><i></i><p id='mark'><u style='display:inline-block;width:150px'>x</u></p>", 150D)]
    [InlineData("auto 1e308fr 1e308fr", "<i></i><b style='grid-column:2/4;width:300px'>x</b><i></i><p id='mark'>x</p>", 150D)]
    public void SpanningItems_ReserveRoomInFractionalColumns(string columns, string items, double expected) {
        bool ratio = columns.StartsWith("auto 1", StringComparison.Ordinal);
        HtmlRenderDocument rendered = RenderFlex("<style>i{display:block;width:" + (ratio ? "0" : "40px") + "}#mark{margin:0;background:#00f}</style>"
            + "<div style='display:grid;font:10px Arial;width:" + (ratio ? "400px" : "300px") + ";grid-template-columns:" + columns + "'>" + items
            + (ratio ? "" : "<p id='mark' style='grid-column:1/3'>x</p>") + "</div>", 500D);

        Assert.InRange(FindFlexShape(rendered, "p#mark").Width, expected - 0.5D, expected + 0.5D);
    }

    [Fact]
    public void RoundedOverflow_ClipsAChildThatFillsItsParent() {
        OfficeRasterImage raster = RasterizeDetails("<div style='display:flex;width:40px;height:40px;overflow:hidden;border-radius:20px'>"
            + "<div style='width:40px;height:40px;background:black'></div></div>");

        AssertPixel(raster, 1, 1, 255, 255, 255);
        AssertPixel(raster, 20, 20, 0, 0, 0);
    }

    [Fact]
    public void DottedBorder_AcceptsSidesWithoutWidth() {
        HtmlRenderDocument rendered = RenderFlex("<div style='width:100px;height:20px;border-style:dotted;border-width:0 .00001px'>Text</div>", 300D);

        Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>());
    }

    [Fact]
    public void RepeatingGradient_PaintsDozensOfCyclesWithDefaultLimits() {
        OfficeRasterImage raster = RasterizeDetails(
            "<div style='width:400px;height:20px;background:repeating-linear-gradient(90deg,black 0 4px,white 4px 8px)'></div>");

        AssertPixel(raster, 2, 10, 0, 0, 0);
        AssertPixel(raster, 398, 10, 255, 255, 255);
        AssertPixel(raster, 394, 10, 0, 0, 0);
    }

    [Fact]
    public void ListItemMarkers_FollowTheItemDisplayAndDoNotAddLines() {
        double AfterList(string type) => Assert.Single(RenderFlex(
            "<ul style='display:flex;margin:0;font:20px/20px Arial;list-style:" + type + "'><li style='margin:0'>i</li></ul><p style='margin:0'>after</p>", 300D)
            .Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "after").LayoutY;
        Assert.Equal(AfterList("none"), AfterList("disc"), 2);

        HtmlRenderDocument menu = RenderFlex("<ul><li style='display:inline-block'>menu</li></ul>", 300D);
        Assert.DoesNotContain(menu.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Source == "list-marker");
    }

    private static OfficeRasterImage RasterizeDetails(string html) =>
        OfficeDrawingRasterRenderer.Render(RenderFlex(html, 450D).Pages[0].CreateDrawing(), background: OfficeColor.White);

    private static void AssertPixel(OfficeRasterImage raster, int x, int y, int red, int green, int blue) {
        OfficeColor pixel = raster.GetPixel(x, y);
        Assert.InRange((int)pixel.R, red - 3, red + 3);
        Assert.InRange((int)pixel.G, green - 3, green + 3);
        Assert.InRange((int)pixel.B, blue - 3, blue + 3);
    }
}
