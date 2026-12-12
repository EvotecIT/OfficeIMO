using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlAbsoluteRootTests {
    [Theory]
    [InlineData("display:flex;justify-content:center")]
    [InlineData("display:grid;justify-content:center;justify-items:center")]
    public void AutomaticRootInsetsKeepTheBorderAtTheOriginAndCenterTheChild(string alignment) {
        var rendered = HtmlRenderTestDriver.Render(
            $"<!doctype html><html style='position:absolute;{alignment};width:100px;box-sizing:border-box;border:1px solid black'>" +
            "<body style='margin:0;width:20px;height:20px'><div style='width:20px;height:20px;background:blue'></div></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, ViewportHeight = 150, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(0, 10).R);
        Assert.Equal(0, raster.GetPixel(99, 10).R);
        Assert.Equal(255, raster.GetPixel(39, 10).R);
        Assert.Equal(0, raster.GetPixel(40, 10).R);
        Assert.Equal(0, raster.GetPixel(59, 10).R);
        Assert.Equal(255, raster.GetPixel(60, 10).R);
    }

    [Theory]
    [InlineData("left:50px;top:30px")]
    [InlineData("right:88px;bottom:58px")]
    public void RootBorderUsesInitialContainingBlockAndLeavesCanvasBackground(string insets) {
        var rendered = HtmlRenderTestDriver.Render(
            $"<!doctype html><html style='position:absolute;{insets};width:50px;height:50px;border:6px solid black;background:yellow'><body></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, ViewportHeight = 150, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(52, 32).R);
        Assert.Equal(0, raster.GetPixel(109, 89).R);
        Assert.Equal(255, raster.GetPixel(49, 29).R);
        Assert.Equal(0, raster.GetPixel(49, 29).B);
    }

    [Theory]
    [InlineData("")]
    [InlineData("position:absolute;left:0;top:0;")]
    public void BodyPaintsContentOverASinglePropagatedBackground(string position) {
        var rendered = HtmlRenderTestDriver.Render(
            "<!doctype html><html style='position:absolute;left:20px;top:10px;width:100px;height:60px'>" +
            $"<body style='{position}margin:0;width:80px;height:50px;background:rgba(255,0,0,.5)'>" +
            "<div style='width:10px;height:10px;background:blue'></div></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, ViewportHeight = 150, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(25, 15).B);
        Assert.Equal(raster.GetPixel(5, 25), raster.GetPixel(50, 25));
    }

    [Fact]
    public void AbsoluteChildOfStaticBodyUsesDocumentRootOrigin() {
        var rendered = HtmlRenderTestDriver.Render(
            "<html style='position:absolute;left:20px;top:10px;width:100px;height:60px'><body style='margin:0'>" +
            "<span style='position:absolute;left:0;top:0;width:10px;height:10px;background:blue'></span></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, ViewportHeight = 150, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(25, 15).R);
        Assert.Equal(255, raster.GetPixel(5, 5).R);
    }

    [Fact]
    public void AbsoluteRootMovesThePageBreakWithTheFollowingBlock() {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:100px;margin:0}html{position:absolute;left:0;top:30px;width:100px}" +
            "body{margin:0}div{height:40px;background:red}div+div{break-before:page;background:blue}</style><div></div><div></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        var first = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        var second = OfficeDrawingRasterRenderer.Render(rendered.Pages[1].CreateDrawing());
        Assert.Equal(0, first.GetPixel(5, 65).B);
        Assert.Equal(0, second.GetPixel(5, 5).R);
    }

    [Theory]
    [InlineData(0, 0)]
    [InlineData(30, 0)]
    [InlineData(30, 10)]
    public void AbsoluteRootReflowsItsContinuationAtTheNewPageWidth(int top, int border) {
        string words = string.Join(" ", Enumerable.Range(1, 180).Select(i => $"word{i}"));
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:180px 100px;margin:0}@page:first{size:300px 100px}" +
            "html{position:absolute;left:0;right:0;top:" + top + "px;border-top:" + border + "px solid black}body{margin:0;font:12px/10px Arial}</style>" +
            "<span style='position:absolute;left:0;top:0;width:10px;height:10px;background:blue'></span>" +
            "<span style='position:absolute;left:0;top:120px;width:10px;height:10px;background:blue'></span>" + words,
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        Assert.Equal(0, OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing()).GetPixel(1, 1 + top + border).R);
        var second = OfficeDrawingRasterRenderer.Render(rendered.Pages[1].CreateDrawing());
        Assert.Equal(255, second.GetPixel(1, 1).R);
        Assert.Equal(0, second.GetPixel(1, 21 + top + border).R);
        Assert.Contains("word180", rendered.Text);
        var continuation = rendered.Pages.Skip(1).SelectMany(page => page.Visuals.OfType<HtmlRenderText>()).ToList();
        Assert.NotEmpty(continuation);
        Assert.All(continuation, run => Assert.True(run.X + run.TextAdvanceWidth <= 180.01D));
    }

    [Theory]
    [InlineData("block")]
    [InlineData("flex")]
    [InlineData("grid")]
    public void BodyOverflowExtendsTheCanvasWhenItsBackgroundPropagates(string display) {
        var rendered = HtmlRenderTestDriver.Render(
            "<html style='position:absolute;left:20px;top:10px;width:100px;height:60px'>" +
            $"<body style='display:{display};margin:0;width:400px;height:300px;background:red'></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, Margins = HtmlRenderMargins.All(0) });
        Assert.Equal(420D, rendered.Pages[0].Width, 3);
        Assert.Equal(310D, rendered.Pages[0].Height, 3);
    }

    [Theory]
    [InlineData("display:block", "", 440, 330)]
    [InlineData("display:flex", "position:absolute;left:0;top:0", 430, 320)]
    [InlineData("display:flex", "flex:none", 440, 330)]
    [InlineData("display:flex;flex-direction:column", "flex:none", 440, 330)]
    [InlineData("display:grid;grid-template-columns:30px 70px;grid-template-rows:20px 40px", "grid-column:2;grid-row:2", 470, 350)]
    public void PropagatedBodyBoundsIncludeRootDecorationsAndItemPlacement(string layout, string item, int right, int bottom) {
        var rendered = HtmlRenderTestDriver.Render(
            "<html style='position:absolute;left:20px;top:10px;width:100px;height:60px;" +
            $"border:10px solid black;padding:10px;{layout}'>" +
            $"<body style='margin:0;width:400px;height:300px;background:red;{item}'></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, Margins = HtmlRenderMargins.All(0) });
        Assert.Equal(right, rendered.Pages[0].Width, 3);
        Assert.Equal(bottom, rendered.Pages[0].Height, 3);
    }

    [Fact]
    public void AbsoluteRootKeepsTheLeadingMarginAfterAPageBreak() {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:100px;margin:0}html{position:absolute;left:0;top:0;width:100px}body{margin:0}</style>" +
            "<div style='height:20px;margin-bottom:30px'></div><div style='margin-top:10px;break-before:page;height:20px;background:blue'></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[1].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(5, 5).R);
        Assert.Equal(0, raster.GetPixel(5, 15).R);
    }

    [Fact]
    public void BodyMarginLeavesRootBorderAndAbsoluteChildAtTheirOriginalPosition() {
        var rendered = HtmlRenderTestDriver.Render(
            "<html style='position:absolute;left:0;top:0;width:100px;height:60px;border-left:2px solid black'>" +
            "<body style='margin:30px 0 0;height:20px'><div style='position:absolute;left:0;top:0;width:10px;height:10px;background:blue'></div></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(0, 5).R);
        Assert.Equal(0, raster.GetPixel(5, 5).R);
        Assert.Equal(255, raster.GetPixel(5, 5).B);
    }

    [Theory]
    [InlineData(0, "F", "")]
    [InlineData(20, "E", "")]
    [InlineData(20, "C", "margin-top:10px;border-top:10px solid black;padding-top:10px")]
    [InlineData(20, "E", "", "html")]
    [InlineData(20, "C", "margin-top:10px;border-top:10px solid black;padding-top:10px", "html")]
    public void AbsoluteRootColumnsUseTheRemainingPageHeight(int top, string firstInSecondColumn, string decoration, string columnOwner = "section") {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:200px 100px;margin:0}html{position:absolute;left:0;top:" + top + "px;width:200px;" + decoration + "}" +
            "body{margin:0}" + columnOwner + "{column-count:2;column-fill:auto;column-gap:0}p{margin:0;height:20px}</style>" +
            "<section><p>A</p><p>B</p><p>C</p><p>D</p><p>E</p><p>F</p></section>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        var firstPage = rendered.Pages[0].Visuals.OfType<HtmlRenderText>();
        var columnStart = Assert.Single(firstPage, run => run.Text == firstInSecondColumn);
        Assert.Equal(100D, columnStart.X, 3);
        Assert.Equal(Assert.Single(firstPage, run => run.Text == "A").Y, columnStart.Y, 3);
    }

    [Fact]
    public void PropagatedBodyExtendsTheCanvasBelowTheRoot() {
        var rendered = HtmlRenderTestDriver.Render(
            "<html style='position:absolute;left:20px;top:10px;width:100px;height:60px'>" +
            "<body style='margin:0;width:100px;height:300px;background:red'></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, Margins = HtmlRenderMargins.All(0) });
        Assert.Equal(310D, rendered.Pages[0].Height, 3);
    }

    [Fact]
    public void AbsoluteChildKeepsTheBottomOfTheReflowedRoot() {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:180px 100px;margin:0}@page:first{size:300px 100px}" +
            "html{position:absolute;left:0;right:0;top:0}body{margin:0}div{height:100px;background:red}</style>" +
            "<div></div><div></div><span style='position:absolute;bottom:0;left:0;width:10px;height:10px;background:blue'></span>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        var second = OfficeDrawingRasterRenderer.Render(rendered.Pages[1].CreateDrawing());
        Assert.Equal(255, second.GetPixel(5, 95).B);
        Assert.Equal(0, second.GetPixel(5, 95).R);
    }

    [Theory]
    [InlineData(100, 100, 400, 50, 520, 160)]
    [InlineData(0, 40, 100, 300, 200, 350)]
    public void PositionedBodyContributesItsResolvedCanvasBounds(int x, int y, int width, int height, int right, int bottom) {
        var rendered = HtmlRenderTestDriver.Render(
            "<html style='position:absolute;left:20px;top:10px;width:100px;height:60px'>" +
            $"<body style='position:absolute;left:{x}px;top:{y}px;margin:0;width:{width}px;height:{height}px;background:red'></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, Margins = HtmlRenderMargins.All(0) });
        Assert.Equal(right, rendered.Pages[0].Width, 3);
        Assert.Equal(bottom, rendered.Pages[0].Height, 3);
    }

    [Fact]
    public void BottomAnchorRetainsOriginalBorderBoxHeight() {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:180px 100px;margin:0}@page:first{size:300px 100px}" +
            "html{position:absolute;left:0;right:0;top:0;height:150px;box-sizing:border-box;border-top:10px solid black}" +
            "body{margin:0}div{background:red}</style><div style='height:90px'></div><div style='height:50px'></div>" +
            "<span style='position:absolute;bottom:0;left:0;width:10px;height:10px;background:blue'></span>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        var second = OfficeDrawingRasterRenderer.Render(rendered.Pages[1].CreateDrawing());
        Assert.Equal(255, second.GetPixel(5, 45).B);
        Assert.Equal(0, second.GetPixel(5, 45).R);
    }

    [Theory]
    [InlineData("flex")]
    [InlineData("grid")]
    public void AbsoluteRootKeepsParallelTableHeadersAndFooters(string display) {
        static string Table(string name) => "<table><thead><tr><th>" + name + "Head</th></tr></thead><tbody>" +
            string.Concat(Enumerable.Range(1, 12).Select(i => $"<tr><td>{name}{i}</td></tr>")) +
            "</tbody><tfoot><tr><td>" + name + "Foot</td></tr></tfoot></table>";
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:320px 220px;margin:10px}html{position:absolute;left:0;top:0;width:300px}" +
            "body{margin:0;font:12px/20px Arial}th,td{padding:0;height:20px}table{border-collapse:collapse;width:140px}" +
            "section{display:" + display + ";grid-template-columns:140px 140px;gap:10px;align-items:start}</style>" +
            "<section>" + Table("Left") + Table("Right") + "</section>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        var text = rendered.Pages[1].Visuals.OfType<HtmlRenderText>().Select(run => run.Text).ToArray();
        foreach (string name in new[] { "Left", "Right" }) {
            Assert.Contains(name + "Head", text);
            Assert.Contains(name + "9", text);
            Assert.Contains(name + "Foot", text);
        }
    }

    [Fact]
    public void PositionedBodyKeepsItsOwnContainingBlockForAbsoluteDescendants() {
        var rendered = HtmlRenderTestDriver.Render(
            "<html style='position:absolute;left:20px;top:10px;width:100px;height:100px'>" +
            "<body style='position:absolute;left:40px;top:30px;margin:0;width:50px;height:50px'>" +
            "<div style='position:absolute;left:0;top:0;width:10px;height:10px;background:blue'></div></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(5, 5).R);
        Assert.Equal(0, raster.GetPixel(65, 45).R);
    }

    [Fact]
    public void AutomaticInsetsUseThePositionedBodyContentOriginOnce() {
        var rendered = HtmlRenderTestDriver.Render(
            "<html style='position:absolute;left:20px;top:10px;width:150px;height:120px'>" +
            "<body style='position:absolute;left:40px;top:30px;margin:20px;width:50px;height:50px'>" +
            "<div style='position:absolute;width:10px;height:10px;background:blue'></div></body></html>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(85, 65).R);
        Assert.Equal(255, raster.GetPixel(105, 85).R);
    }

    [Fact]
    public void KeptOverflowDoesNotDeferFollowingFlowUnderAnAbsoluteRoot() {
        var rendered = HtmlRenderTestDriver.Render(
            "<!doctype html><style>@page{size:700px 100px;margin:0}html{position:absolute;left:0;top:0;width:700px}" +
            "html,body,p{margin:0;padding:0;font:14px/20px Arial}p{orphans:1;widows:1}</style>" +
            "<div style='height:60px'>Lead</div><div style='height:20px'><p>Inner</p>" +
            "<p style='break-inside:avoid'>One<br>Two<br>Three</p></div><p style='padding-left:300px'>After</p>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        var first = rendered.Pages[0].Visuals.OfType<HtmlRenderText>();
        Assert.Equal(80D, Assert.Single(first, text => text.Text == "After").Y, 3);
        Assert.DoesNotContain(first, text => text.Text == "One");
        Assert.Equal(0D, Assert.Single(rendered.Pages[1].Visuals.OfType<HtmlRenderText>(), text => text.Text == "One").Y, 3);
    }

    [Theory]
    [InlineData(0, 0, 40D)]
    [InlineData(10, 15, 65D)]
    public void PositionedBodyPaintContinuesBeyondTheAbsoluteRootHeight(int rootTop, int bodyTop, double expectedY) {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:100px;margin:0}html,body{position:absolute;left:0;top:0;width:100px;margin:0}" +
            "html{height:60px;top:" + rootTop + "px}body{height:300px;top:" + bodyTop + "px;font:14px/20px Arial}</style>" +
            "<div style='height:240px'></div><div>Tail</div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        Assert.Equal(expectedY, Assert.Single(rendered.Pages[2].Visuals.OfType<HtmlRenderText>(), text => text.Text == "Tail").Y, 3);
    }

    [Theory]
    [InlineData(20, "break-before:page")]
    [InlineData(40, "break-inside:avoid;orphans:1;widows:1")]
    [InlineData(40, "orphans:2;widows:2")]
    [InlineData(20, "break-before:page", "height:400px;padding-top:10px")]
    public void PositionedBodyPreservesParagraphBreaks(int leadHeight, string rule, string rootStyle = "") {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:200px 100px;margin:0}html,body{position:absolute;left:0;width:200px;margin:0}" +
            "html{top:5px;" + rootStyle + "}body{top:15px;height:300px;font:14px/20px Arial}p{margin:0;" + rule + "}</style>" +
            "<div style='height:" + leadHeight + "px'>Lead</div><p>One<br>Two<br>Three</p>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        var first = rendered.Pages[0].Visuals.OfType<HtmlRenderText>();
        Assert.Equal(20D, Assert.Single(first, text => text.Text == "Lead").Y, 3);
        Assert.DoesNotContain(first, text => text.Text == "One");
        var second = rendered.Pages[1].Visuals.OfType<HtmlRenderText>();
        Assert.Equal(0D, Assert.Single(second, text => text.Text == "One").Y, 3);
        Assert.Equal(40D, Assert.Single(second, text => text.Text == "Three").Y, 3);
    }
}
