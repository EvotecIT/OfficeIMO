using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // The side strip is 300px high, the top strip 60px. Every letter is 10px wide, every line 20px high.
    [Theory]
    [InlineData("left-middle", "writing-mode:vertical-rl;height:max-content", 100D, 100D)]
    [InlineData("left-middle", "writing-mode:vertical-rl;height:min-content", 100D, 50D)]
    [InlineData("left-middle", "writing-mode:vertical-rl;height:fit-content(70px)", 100D, 70D)]
    [InlineData("left-middle", "writing-mode:vertical-lr;height:max-content;width:max-content;padding:5px", 30D, 110D)]
    [InlineData("left-middle", "writing-mode:vertical-rl;height:60px;width:max-content", 40D, 60D)]
    [InlineData("top-center", "writing-mode:sideways-lr;width:max-content", 40D, 60D)]
    [InlineData("top-left-corner", "writing-mode:vertical-rl;width:max-content;height:50px", 40D, 50D)]
    public void HtmlPageMarginVerticalText_LinesRunAlongTheHeightOfTheBox(
        string position, string declaration, double expectedWidth, double expectedHeight) {
        HtmlRenderDocument rendered = RenderSideCornerMargins("@" + position + "{content:'ALPHA BETA';" + declaration + "}");
        HtmlRenderPage page = Assert.Single(rendered.Pages);
        HtmlRenderSemanticGroup box = PageMarginGeometryBox(page, position);

        Assert.Equal(expectedWidth, box.Width, 6);
        Assert.Equal(expectedHeight, box.Height, 6);
        Assert.Equal(HtmlRenderSemanticGroupRole.Artifact, box.Role);
        Assert.Contains(EnumerateRenderVisuals(box.Visuals).OfType<HtmlRenderLogicalTextGroup>(), group => PageMarginTypographyCompact(group.Text) == "ALPHABETA");
        Assert.Equal("BODY", rendered.Text.Trim());
        rendered.ThrowIfLoss();
    }

    // The left strip covers 0 to 100 across and 60 to 360 down. The text needs one line of 20px by 100px.
    [Theory]
    [InlineData("writing-mode:vertical-rl;vertical-align:top;text-align:left", 80, 60)]
    [InlineData("writing-mode:vertical-rl;vertical-align:bottom;text-align:right", 0, 260)]
    [InlineData("writing-mode:vertical-lr;vertical-align:top;text-align:center", 0, 160)]
    [InlineData("writing-mode:sideways-lr;vertical-align:middle;text-align:left", 40, 260)]
    public void HtmlPageMarginVerticalText_AlignmentFollowsTheLines(string declaration, int left, int top) {
        HtmlRenderPage page = Assert.Single(RenderSideCornerMargins("@left-middle{content:'AAAAAAAAAA';" + declaration + "}", "<p></p>").Pages);
        OfficeRasterImage pixels = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());
        var ink = new List<(int X, int Y)>();
        for (int y = 0; y < pixels.Height; y++)
            for (int x = 0; x < pixels.Width; x++)
                if (pixels.GetPixel(x, y) != OfficeColor.White) ink.Add((x, y));

        Assert.NotEmpty(ink);
        Assert.InRange(ink.Min(point => point.X), left, left + 19);
        Assert.InRange(ink.Max(point => point.X), left, left + 19);
        Assert.InRange(ink.Min(point => point.Y), top, top + 9);
        Assert.InRange(ink.Max(point => point.Y), top + 90, top + 99);
    }

    [Theory]
    [InlineData("html{writing-mode:vertical-rl}", "", true)]
    [InlineData("@page{writing-mode:vertical-rl}", "", true)]
    [InlineData("@page{writing-mode:vertical-rl}", "writing-mode:horizontal-tb", false)]
    public void HtmlPageMarginVerticalText_WritingModeIsInheritedFromThePage(string rule, string declaration, bool vertical) {
        HtmlRenderDocument rendered = RenderSideCornerMargins("@left-middle{content:'ALPHA BETA';height:max-content;" + declaration + "}",
            "<style>" + rule + "</style><p>BODY</p>");

        Assert.Equal(vertical ? 100D : 20D, PageMarginGeometryBox(Assert.Single(rendered.Pages), "left-middle").Height, 6);
    }

    [Fact]
    public void HtmlPageMarginVerticalText_WidthFollowsTheHeightThatTheBoxesShare() {
        const string box = "{content:'ALPHA BETA GAMMA DELTA';writing-mode:vertical-rl;width:max-content}";
        HtmlRenderDocument rendered = RenderSideCornerMargins("@left-top" + box + "@left-bottom" + box);
        HtmlRenderPage page = Assert.Single(rendered.Pages);

        // One line of 220px would fit the whole side of 300px, but each box gets half of it.
        foreach (string position in new[] { "left-top", "left-bottom" }) {
            Assert.Equal(150D, PageMarginGeometryBox(page, position).Height, 6);
            Assert.Equal(40D, PageMarginGeometryBox(page, position).Width, 6);
        }
        rendered.ThrowIfLoss();
    }

    [Theory]
    [InlineData("vertical-rl", 20D)]
    [InlineData("sideways-rl", 10D)]
    public void HtmlPageMarginVerticalText_CharacterUnitsMeasureUprightText(string mode, double expected) {
        HtmlRenderDocument rendered = RenderSideCornerMargins(
            "@left-middle{content:'A';writing-mode:" + mode + ";text-orientation:upright;line-height:1ch;width:max-content;height:50px}");

        Assert.Equal(expected, PageMarginGeometryBox(Assert.Single(rendered.Pages), "left-middle").Width, 6);
    }

    [Theory]
    [InlineData("ALPHA BETA GAMMA", "height:50px;width:30px", "margin-width")]
    [InlineData("A", "height:1px;width:30px", "margin-height")]
    public void HtmlPageMarginVerticalText_LinesOutsideTheBoxAreCutWithANotice(string text, string size, string detail) {
        HtmlRenderDocument rendered = RenderSideCornerMargins("@left-middle{content:'" + text + "';writing-mode:vertical-rl;" + size + "}");

        Assert.Contains(rendered.NativeDiagnostics, diagnostic => diagnostic.Source == "@page @left-middle"
            && diagnostic.Detail == detail && diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }
}
