using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Theory]
    [InlineData("<table width='400' cellspacing='0'><tr><td align='center'>{0}</td></tr></table>", 150D)]
    [InlineData("<table width='400' cellspacing='0'><tr align='right'><td>{0}</td></tr></table>", 300D)]
    [InlineData("<div align='center'>{0}</div>", 150D)]
    [InlineData("<center>{0}</center>", 150D)]
    [InlineData("<div style='text-align:center'>{0}</div>", 0D)]
    public void LegacyAlignment_MovesANestedTableButNotTheTextInside(string wrapper, double expected) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}td{padding:0}</style>" + wrapper.Replace("{0}",
            "<table id='inner' width='100' cellspacing='0' style='background:#eee'><tr><td>x</td></tr></table>"), 400D);

        Assert.Equal(expected, FindFlexShape(rendered, "table#inner").X, 1);
        HtmlRenderText text = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>());
        if (expected > 0D) Assert.Equal(expected, text.X, 1);
    }

    [Theory]
    [InlineData("border:0;border-top:1px solid #ff0000", 1D)]
    [InlineData("border:none;height:3px;background:#ff0000", 3D)]
    [InlineData("height:3px;background:#ff0000;border-width:0", 3D)]
    public void HorizontalRule_UsesItsOwnBorderAndBackground(string style, double height) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body,hr{margin:0}</style><hr style='" + style
            + "'><div id='next' style='background:#00f'>next</div>", 400D);

        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(), shape =>
            (shape.Shape.FillColor ?? shape.Shape.StrokeColor) == OfficeColor.FromRgb(255, 0, 0));
        Assert.DoesNotContain(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(), shape =>
            shape.Shape.StrokeColor == OfficeColor.Black);
        Assert.Equal(height, FindFlexShape(rendered, "div#next").Y, 2);
    }

    [Theory]
    [InlineData("top:5px;right:10px;width:20px;height:8px", 70D, 5D, 20D, 8D)]
    [InlineData("top:0;left:0;width:4px;height:100%", 0D, 0D, 4D, 60D)]
    [InlineData("inset:10px", 10D, 10D, 80D, 40D)]
    [InlineData("inset:0;margin:auto;width:20px;height:20px", 40D, 20D, 20D, 20D)]
    public void PositionedGeneratedBox_IsPlacedAndSizedByItsInsets(string style, double x, double y, double width, double height) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}#card{position:relative;width:100px;height:60px}"
            + "#card::after{content:'';position:absolute;background:#ff0000;" + style + "}</style><div id='card'>Card</div>", 400D);

        HtmlRenderShape box = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(),
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(255, 0, 0));
        Assert.Equal((x, y, width, height), (Math.Round(box.X, 2), Math.Round(box.Y, 2), Math.Round(box.Width, 2), Math.Round(box.Height, 2)));
    }

    [Fact]
    public void EmptyGeneratedFlexItems_DrawTheLinesOfADivider() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}div{display:flex;align-items:center}"
            + "div::before,div::after{content:'';flex:1;height:2px;background:#ff0000}</style><div>or</div>", 400D);

        HtmlRenderShape[] lines = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>()
            .Where(shape => shape.Shape.FillColor == OfficeColor.FromRgb(255, 0, 0)).OrderBy(shape => shape.X).ToArray();
        HtmlRenderText text = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>());
        Assert.Equal(2, lines.Length);
        Assert.Equal(lines[0].Width, lines[1].Width, 1);
        Assert.Equal(400D, lines[1].X + lines[1].Width, 1);
        Assert.InRange(text.X, lines[0].X + lines[0].Width - 0.01D, lines[1].X);
    }

    [Fact]
    public void BorderBesideATransparentSide_IsCutIntoATriangle() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}</style>"
            + "<div id='arrow' style='width:0;border:10px solid transparent;border-top-color:#ff0000;border-bottom:0'></div>", 400D);

        HtmlRenderShape arrow = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(),
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(255, 0, 0));
        Assert.Equal((0D, 0D, 20D, 10D), (arrow.X, arrow.Y, arrow.Width, arrow.Height));
        Assert.Equal(new[] { 0D, 20D, 10D, 10D }, arrow.Shape.Points.Select(point => point.X));
    }

    [Fact]
    public void ListWithoutMarkers_HasNoGapBetweenItsItems() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body,ul{margin:0;padding:0;font:16px/20px Arial}ul{list-style:none}li{background:#eee}</style>"
            + "<ul><li>One</li><li id='two'>Two</li></ul>", 400D);

        Assert.Equal(20D, FindFlexShape(rendered, "li#two").Y, 2);
    }
}
