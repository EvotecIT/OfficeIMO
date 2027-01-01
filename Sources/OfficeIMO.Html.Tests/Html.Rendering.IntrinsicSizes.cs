using OfficeIMO.Html;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Content-based sizes of boxes other than ordinary blocks. The expected sizes are those that browsers give.</summary>
public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData("float:left;width:min-content", 50D)]
    [InlineData("float:left;width:20px;min-width:max-content", 90D)]
    [InlineData("position:absolute;left:30px;width:fit-content", 70D)]
    [InlineData("position:absolute;width:fit-content(60%)", 60D)]
    [InlineData("width:fit-content(60%)", 60D)]
    [InlineData("display:flex;gap:6px;width:max-content", 96D)]
    [InlineData("display:inline-flex;gap:6px;width:max-content", 96D)]
    [InlineData("display:flex;flex-direction:column;width:max-content", 50D)]
    [InlineData("display:grid;gap:6px;grid-template-columns:1fr 1fr;width:max-content", 106D)]
    [InlineData("display:inline-grid;gap:6px;grid-template-columns:auto auto;max-width:min-content", 96D)]
    [InlineData("column-count:2;column-gap:12px;width:max-content", 192D)]
    [InlineData("display:flex;column-count:2;column-gap:0;width:max-content", 90D)]
    [InlineData("display:inline-grid;grid-template-columns:repeat(auto-fit,minmax(80px,1fr))", 80D)]
    [InlineData("width:-webkit-max-content", 90D)]
    public void HtmlIntrinsicSize_WidthFollowsTheContentOfEveryBox(string declarations, double expected) {
        HtmlRenderDocument rendered = RenderIntrinsicWidth(declarations, 100D);

        Assert.Equal(expected, TableGeometryShape(rendered, "div#sized").Width, 3);
        rendered.ThrowIfLoss();
    }

    [Theory]
    [InlineData("display:flex", "width:max-content", 90D)]
    [InlineData("display:flex", "flex:1;max-width:min-content", 50D)]
    [InlineData("display:flex;flex-direction:column", "width:fit-content", 90D)]
    [InlineData("display:grid", "width:min-content", 50D)]
    [InlineData("display:grid;grid-template-columns:120px 1fr", "width:fit-content(50%)", 60D)]
    public void HtmlIntrinsicSize_FlexAndGridItemsAreNotStretchedToTheirContainer(string container, string item, double expected) {
        string html = TableGeometrySource("<div style='width:300px;" + container + "'><div id='sized' style='background:lime;" + item + "'>"
            + IntrinsicWidthAtoms + "</div></div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(expected, TableGeometryShape(rendered, "div#sized").Width, 3);
        rendered.ThrowIfLoss();
    }

    [Theory]
    [InlineData("<table style='border-spacing:0'><tr><td style='padding:0;width:70px;height:10px'></td></tr></table>", 70D)]
    [InlineData("<div style='display:flex;gap:6px'>" + IntrinsicWidthAtoms + "</div>", 96D)]
    [InlineData("<div style='display:grid;grid-template-columns:1fr 2fr'>" + IntrinsicWidthAtoms + "</div>", 120D)]
    [InlineData("<div style='display:inline-grid;grid-template-columns:1fr 1fr'><div style='grid-column:span 2'>" + IntrinsicWidthAtoms + "</div></div>", 90D)]
    [InlineData("<div style='display:grid;grid-template-columns:minmax(100px,.5fr) minmax(0,2fr)'><div style='grid-column:span 2;width:300px;height:10px'></div></div>", 300D)]
    [InlineData("<div style='column-count:2;column-gap:0'><div style='column-span:all;width:100px;height:10px'></div></div>", 100D)]
    [InlineData("<div style='column-count:2;column-gap:0'><div style='column-span:all;width:100px;height:10px'></div>" + IntrinsicWidthAtoms + "</div>", 180D)]
    [InlineData("<div style='display:flex'><div style='width:min-content;flex:0 0 200px'>" + IntrinsicWidthAtoms + "</div></div>", 200D)]
    [InlineData("<div style='display:flex'><div style='width:max-content;flex:0 0 20px'>" + IntrinsicWidthAtoms + "</div></div>", 50D)]
    [InlineData("<table style='width:20px;min-width:max-content;border-spacing:0'><tr><td style='padding:0'>" + IntrinsicWidthAtoms + "</td></tr></table>", 90D)]
    [InlineData("<div style='width:fit-content(10%)'>" + IntrinsicWidthAtoms + "</div>", 90D)]
    [InlineData("<div style='min-width:fit-content(10%);width:20px'>" + IntrinsicWidthAtoms + "</div>", 50D)]
    public void HtmlIntrinsicSize_WrapperMeasuresSpecializedContent(string content, double expected) {
        string html = TableGeometrySource("<div id='sized' style='background:lime;width:max-content'>" + content + "</div>");
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(expected, TableGeometryShape(rendered, "div#sized").Width, 3);
        rendered.ThrowIfLoss();
    }

    [Theory]
    [InlineData("height:max-content", 30D)]
    [InlineData("height:10px;min-height:min-content", 30D)]
    [InlineData("height:90px;max-height:fit-content", 30D)]
    [InlineData("height:50px;min-height:min-content", 50D)]
    [InlineData("height:10px;min-height:min-content;box-sizing:border-box;padding:5px 0", 40D)]
    [InlineData("min-height:min-content;max-height:1px", 30D)]
    [InlineData("display:flow-root;height:10px;min-height:min-content;margin-bottom:-100px", 30D)]
    [InlineData("position:absolute;top:0;bottom:0;height:fit-content", 30D)]
    [InlineData("display:flex;height:90px;max-height:max-content", 30D)]
    public void HtmlIntrinsicSize_HeightLimitsUseTheContentHeight(string declarations, double expected) {
        AssertIntrinsicHeight("<div style='position:relative;height:200px'><div id='sized' style='background:lime;" + declarations
            + "'><div style='width:40px;height:30px'></div></div></div>", expected);
    }

    [Theory]
    [InlineData("display:flex;height:80px", "height:fit-content", 30D)]
    [InlineData("display:grid;height:80px", "height:min-content", 30D)]
    [InlineData("display:flex;flex-direction:column;height:80px", "flex:1;max-height:max-content", 30D)]
    public void HtmlIntrinsicSize_ContentHeightIsNotStretched(string container, string item, double expected) {
        AssertIntrinsicHeight("<div style='" + container + "'><div id='sized' style='background:lime;" + item
            + "'><div style='width:40px;height:30px'></div></div></div>", expected);
    }

    [Theory]
    [InlineData("width:10px;min-width:min-content", 120D, 60D)]
    [InlineData("width:300px;max-width:max-content", 120D, 60D)]
    [InlineData("height:10px;min-height:fit-content", 120D, 60D)]
    [InlineData("width:max-content;height:30px", 60D, 30D)]
    public void HtmlIntrinsicSize_ImageUsesItsOwnSizeAndRatio(string declarations, double width, double height) {
        string source = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(120, 60));
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(TableGeometrySource("<img style='" + declarations + "' src='" + source + "'>"),
            TableGeometryOptions());
        HtmlRenderImage image = Assert.Single(rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderImage>());

        Assert.Equal(width, image.Width, 3);
        Assert.Equal(height, image.Height, 3);
        rendered.ThrowIfLoss();
    }

    [Theory]
    [InlineData("width:fit-content")]
    [InlineData("width:20px;min-width:max-content")]
    [InlineData("width:400px;max-width:max-content;box-sizing:border-box")]
    public void HtmlIntrinsicSize_ControlKeepsItsDefaultWidth(string declarations) {
        double Width(string style) => TableGeometryShape(HtmlRenderTestDriver.Render(
            TableGeometrySource("<input id='sized' value='Text' style='background:lime;" + style + "'>"), TableGeometryOptions()), "input#sized").Width;

        Assert.Equal(Width(string.Empty), Width(declarations), 3);
    }

    [Theory]
    [InlineData("width:max-content;height:20px;min-height:min-content", false)]
    [InlineData("display:grid;height:20px;min-height:min-content", true)]
    public void HtmlIntrinsicSize_DeeplyNestedLimitsStayWithinTheLayoutLimits(string declarations, bool loss) {
        const int depth = 60;
        string html = TableGeometrySource(string.Concat(Enumerable.Repeat("<div style='" + declarations + "'>", loss ? depth : depth / 2))
            + "Text" + string.Concat(Enumerable.Repeat("</div>", loss ? depth : depth / 2)));
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, TableGeometryOptions());

        Assert.Equal(loss, rendered.NativeDiagnostics.Any(item => item.Code == HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported));
    }

    [Fact]
    public void HtmlIntrinsicSize_AutomaticMarginsReplaceTheDefaultMarginsOfAFigure() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(TableGeometrySource("<div style='width:100px'><figure id='sized' "
            + "style='background:lime;width:fit-content;margin:0 auto'>" + IntrinsicWidthAtoms + "</figure></div>"), TableGeometryOptions());
        HtmlRenderShape figure = TableGeometryShape(rendered, "figure#sized");

        Assert.Equal(90D, figure.Width, 3);
        Assert.Equal(5D, figure.X, 3);
    }

    [Fact]
    public void HtmlIntrinsicSize_HeightLimitExcludesMarginsThatLeaveTheBox() =>
        AssertIntrinsicHeight("<div id='sized' style='background:lime;height:10px;min-height:min-content;margin:10px 0'>"
            + "<div style='margin:20px 0;height:30px'></div></div>", 30D);

    [Fact]
    public void HtmlIntrinsicSize_LimitedPositionedBoxIsCentred() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(TableGeometrySource("<div style='position:relative;width:300px;height:60px'>"
            + "<div id='sized' style='background:lime;position:absolute;left:0;right:0;margin:0 auto;max-width:min-content'>"
            + IntrinsicWidthAtoms + "</div></div>"), TableGeometryOptions());
        HtmlRenderShape box = TableGeometryShape(rendered, "div#sized");

        Assert.Equal(50D, box.Width, 3);
        Assert.Equal(125D, box.X, 3);
    }

    [Fact]
    public void HtmlIntrinsicSize_ButtonLimitUsesAllLinesOfItsLabel() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(TableGeometrySource("<button id='sized' style='background:lime;white-space:pre;"
            + "line-height:20px;padding:0;border:0;height:1px;min-height:min-content'>A\nB</button>"), TableGeometryOptions());

        Assert.Equal(40D, TableGeometryShape(rendered, "button#sized").Height, 3);
    }

    [Fact]
    public void HtmlIntrinsicSize_CharacterUnitsBesideAPercentageUseTheFontOfTheBox() {
        double Width(string child) => TableGeometryShape(HtmlRenderTestDriver.Render(TableGeometrySource(
            "<div style='display:grid;grid-template-columns:120px 1fr;width:360px'><div id='sized' style='background:lime;font-size:12px;"
            + "width:0;min-width:fit-content(calc(45% + 2ch))'>" + IntrinsicWidthAtoms + child + "</div></div>"),
            TableGeometryOptions()), "div#sized").Width;

        Assert.InRange(Width(string.Empty), 51D, 89D);
        Assert.Equal(Width(string.Empty), Width("<span style='position:absolute;font-size:40px;width:1ch'></span>"), 3);
    }

    [Theory]
    [InlineData("vertical-rl")]
    [InlineData("sideways-rl")]
    public void HtmlIntrinsicSize_HeightOfVerticalTextReportsALoss(string writingMode) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(TableGeometrySource("<div style='height:max-content;writing-mode:"
            + writingMode + "'>Text</div>"), TableGeometryOptions());

        Assert.Contains(rendered.NativeDiagnostics, item => item.Code == HtmlRenderDiagnosticCodes.IntrinsicSizeUnsupported);
    }

    private static void AssertIntrinsicHeight(string body, double expected) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(TableGeometrySource(body), TableGeometryOptions());

        Assert.Equal(expected, TableGeometryShape(rendered, "div#sized").Height, 3);
        rendered.ThrowIfLoss();
    }
}
