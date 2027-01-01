using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // Every letter and space is 10px wide and every line 20px high.
    [Theory]
    [InlineData("", "content:'ALPHA BETA';letter-spacing:2px", 120D, 20D)]
    [InlineData("html{letter-spacing:2px}body{letter-spacing:0}", "content:'ALPHA BETA'", 120D, 20D)]
    [InlineData("@page{letter-spacing:2px}", "content:'ALPHA BETA';letter-spacing:normal", 100D, 20D)]
    [InlineData("@page{letter-spacing:2px;word-spacing:5px}", "content:'ALPHA BETA';letter-spacing:initial;word-spacing:initial", 100D, 20D)]
    [InlineData("", "content:'A B C';word-spacing:5px", 60D, 20D)]
    [InlineData("", "content:'A  B\\A CC'", 40D, 40D)]
    [InlineData("", "content:'A  B\\A CC';white-space:pre", 40D, 40D)]
    [InlineData("", "content:'A  B\\A CC';white-space:normal", 60D, 20D)]
    [InlineData("", "content:'A  B\\A CC';white-space:pre-line", 30D, 40D)]
    [InlineData("@page{white-space:nowrap}", "content:'ALPHA BETA';width:min-content", 100D, 20D)]
    [InlineData("", "content:'ALPHA BETA';white-space:nowrap;width:50px", 50D, 20D)]
    public void HtmlPageMarginTextDetails_DecideTheSizeOfTheText(string rule, string declarations, double width, double height) {
        HtmlRenderDocument rendered = RenderSideCornerMargins("@left-middle{width:max-content;height:max-content;" + declarations + "}",
            "<style>" + rule + "</style><p>BODY</p>");
        HtmlRenderSemanticGroup box = PageMarginGeometryBox(Assert.Single(rendered.Pages), "left-middle");

        Assert.Equal(width, box.Width, 6);
        Assert.Equal(height, box.Height, 6);
    }

    [Theory]
    [InlineData("uppercase", "HEAD LINE")]
    [InlineData("capitalize", "Head Line")]
    public void HtmlPageMarginTextDetails_TransformGeneratedText(string transform, string expected) {
        HtmlRenderDocument rendered = RenderSideCornerMargins("@top-center{content:'head line';text-transform:" + transform + "}");

        Assert.Contains(EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).OfType<HtmlRenderText>(), text => text.Text == expected);
    }

    // The left strip is 100px wide and the text 40px.
    [Theory]
    [InlineData("ltr", "start", 0)]
    [InlineData("ltr", "end", 60)]
    [InlineData("rtl", "start", 60)]
    [InlineData("rtl", "end", 0)]
    public void HtmlPageMarginTextDetails_AlignmentFollowsTheDirection(string direction, string alignment, int left) {
        HtmlRenderPage page = Assert.Single(RenderSideCornerMargins(
            "@left-middle{content:'AAAA';direction:" + direction + ";text-align:" + alignment + "}", "<p></p>").Pages);
        OfficeRasterImage pixels = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());
        int[] ink = Enumerable.Range(0, pixels.Width).Where(x => Enumerable.Range(0, pixels.Height).Any(y => pixels.GetPixel(x, y) != OfficeColor.White)).ToArray();

        Assert.InRange(ink.Min(), left, left + 9);
        Assert.InRange(ink.Max(), left + 30, left + 39);
    }

    // The long line starts at the start edge of its 50px wide box, and the short one stays aligned in the box.
    [Theory]
    [InlineData("right", 30)]
    [InlineData("center", 15)]
    public void HtmlPageMarginTextDetails_ShortLinesStayAlignedBesideLongOnes(string alignment, int left) {
        HtmlRenderPage page = Assert.Single(RenderSideCornerMargins(
            "@left-middle{content:'AAAAAAAA\\A AA';white-space:pre;width:50px;height:max-content;text-align:" + alignment + "}", "<p></p>").Pages);
        HtmlRenderText[] lines = EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderText>().SelectMany(text => text.GetWrappedPaintFragments()).ToArray();
        double box = PageMarginGeometryBox(page, "left-middle").X;

        Assert.Equal(new[] { box, box + left }, lines.Select(line => line.X));
    }
}
