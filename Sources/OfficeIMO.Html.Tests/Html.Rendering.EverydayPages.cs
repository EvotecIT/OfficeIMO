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
    [InlineData("flex")]
    [InlineData("flex;flex-direction:column")]
    [InlineData("grid")]
    public void GeneratedOverlay_StaysBelowItemsOnAHigherLayer(string display) {
        HtmlRenderDocument rendered = RenderFlex("<style>#hero{position:relative;z-index:0;height:60px;display:" + display + "}"
            + "#hero::before{content:'';position:absolute;inset:0;background:#f00;z-index:1}#item{position:relative;z-index:2;background:#ff0}</style>"
            + "<div id='hero'><div id='item'>Title</div></div>", 300D);
        List<OfficeColor?> fills = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>().Select(shape => shape.Shape.FillColor).ToList();

        Assert.InRange(fills.IndexOf(OfficeColor.FromRgb(255, 0, 0)), 0, fills.IndexOf(OfficeColor.FromRgb(255, 255, 0)) - 1);
    }

    [Theory]
    [InlineData("row-reverse", "flex-end", false)]
    [InlineData("row-reverse", "flex-start", true)]
    [InlineData("row", "flex-end", true)]
    [InlineData("row-reverse", "left", false)]
    [InlineData("row", "right", true)]
    public void GeneratedFlexText_FollowsTheDirectionOfItsBox(string direction, string justify, bool right) {
        HtmlRenderDocument rendered = RenderFlex("<style>body{margin:0}p{margin:0}p::before{content:'Label';display:flex;width:200px;flex-direction:"
            + direction + ";justify-content:" + justify + "}</style><p></p>", 300D);

        HtmlRenderText text = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>());
        if (right) Assert.InRange(text.X + text.Width, 195D, 210D);
        else Assert.Equal(0D, text.X, 1);
    }

    [Theory]
    [InlineData("border-bottom:1px solid #ff0000", "border-bottom,border-top")]
    [InlineData("border-width:0 0 1px", "border-bottom")]
    [InlineData("border:none", "")]
    [InlineData("background:none", "border-top")]
    [InlineData("background:transparent", "border-top")]
    [InlineData("height:2px;background:#ff0000", "")]
    [InlineData("background:#ff0000", "border-top")]
    [InlineData("min-height:2px;background:#ff0000", "")]
    [InlineData("min-height:2px;background:#ff0000;border-top-color:#0000ff", "border-top")]
    [InlineData("border-style:none none solid", "border-bottom")]
    public void HorizontalRule_KeepsItsDefaultLineOnlyWhereTheTopBorderIsNotStyled(string style, string expected) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><hr id='rule' style='" + style + "'>", 400D);

        string[] sides = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>()
            .Where(shape => shape.Source?.StartsWith("hr#rule:border-", StringComparison.Ordinal) == true)
            .Select(shape => shape.Source!.Substring("hr#rule:".Length)).Distinct().OrderBy(side => side, StringComparer.Ordinal).ToArray();
        Assert.Equal(expected, string.Join(",", sides));
    }

    [Theory]
    [InlineData("", "Title", true)]
    [InlineData("", "<h3>Title</h3>", true)]
    [InlineData("summary::marker{content:''}", "Title", false)]
    [InlineData("summary{font-size:0}", "<span style='font-size:16px'>Title</span>", false)]
    public void DisclosureTriangle_FollowsTheSummary(string css, string summary, bool triangle) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>" + css + "</style><details><summary>" + summary + "</summary>Body</details>", 400D);

        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();
        Assert.Equal("Title", Assert.Single(visuals.OfType<HtmlRenderText>()).Text);
        Assert.Equal(triangle, visuals.OfType<HtmlRenderShape>().Any(shape => shape.Shape.Kind == OfficeShapeKind.Polygon));
    }

    [Theory]
    [InlineData("position:absolute;width:200px", "absolute", 10D)]
    [InlineData("position:absolute;width:200px", "fixed", null)]
    [InlineData("position:relative;width:200px", "absolute", 10D)]
    [InlineData("width:200px", "absolute", null)]
    public void OutOfFlowGeneratedBox_TakesNoSpaceFromFlexItems(string container, string position, double? barX) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}#row{display:flex;" + container + "}"
            + "#row::before{content:'';position:" + position + ";left:10px;top:0;width:50px;height:4px;background:#ff0000}</style><div id='row'><p style='margin:0'>Text</p></div>", 400D);

        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();
        Assert.InRange(Assert.Single(visuals.OfType<HtmlRenderText>()).X, 0D, 1D);
        double[] bars = visuals.OfType<HtmlRenderShape>().Where(shape => shape.Shape.FillColor == OfficeColor.FromRgb(255, 0, 0)).Select(shape => shape.X).ToArray();
        Assert.Equal(barX.HasValue ? new[] { barX.Value } : Array.Empty<double>(), bars);
    }

    [Fact]
    public void GeneratedFlexItem_GrowsToItsShareAndKeepsItsTextAlignment() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}#line{display:flex;width:100px}"
            + "#line::before{content:'';width:10px;height:2px;flex-grow:1;background:#ff0000}"
            + "#text::before{content:'WWWW\\A i';white-space:pre;display:flex;justify-content:flex-start;text-align:right}</style>"
            + "<div id='line'></div><div id='text'></div>", 400D);

        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();
        Assert.Equal(100D, Assert.Single(visuals.OfType<HtmlRenderShape>(), shape => shape.Shape.FillColor == OfficeColor.FromRgb(255, 0, 0)).Width, 2);
        HtmlRenderText wide = Assert.Single(visuals.OfType<HtmlRenderText>(), text => text.Text.Trim() == "WWWW");
        HtmlRenderText narrow = Assert.Single(visuals.OfType<HtmlRenderText>(), text => text.Text.Trim() == "i");
        Assert.InRange(wide.X, 0D, 1D);
        Assert.True(narrow.X > wide.X + 20D && narrow.X < 200D);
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

    [Theory]
    [InlineData("")]
    [InlineData("text")]
    public void PositionedGeneratedText_IsPaintedWhenItsHostIsAbsolutelyPositioned(string content) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>#host{position:absolute;top:20px;left:10px;width:90px;height:30px}"
            + "#host::before{content:'Badge';position:absolute;top:5px;left:7px}</style><div id='host'>" + content + "</div>", 400D);

        HtmlRenderText badge = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), text => text.Text == "Badge");
        Assert.Equal(17D, badge.X, 2);
    }

    [Theory]
    [InlineData("direction:rtl", 180D, 0D)]
    [InlineData("direction:rtl;display:flex", 180D, 0D)]
    [InlineData("direction:rtl;display:flex;flex-direction:row-reverse", 0D, 0D)]
    [InlineData("display:flex;justify-content:center;align-items:center", 90D, 10D)]
    [InlineData("direction:rtl;display:flex;flex-direction:column;justify-content:center;align-items:flex-end", 0D, 10D)]
    [InlineData("display:grid;justify-items:center;align-items:end", 90D, 20D)]
    public void PositionedGeneratedBox_StandsWhereItsHostAlignsIt(string host, double x, double y) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}#host{position:relative;width:200px;height:30px;" + host
            + "}#host::before{content:'';position:absolute;width:20px;height:10px;background:#ff0000}</style><div id='host'></div>", 400D);

        HtmlRenderShape box = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(),
            shape => shape.Shape.FillColor == OfficeColor.FromRgb(255, 0, 0));
        Assert.Equal(x, box.X, 1);
        Assert.Equal(y, box.Y, 1);
    }

    [Fact]
    public void DisclosureMarker_StandsBesideTheTitleAndUsesItsOwnStyle() {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>summary{font:16px/20px Arial}summary::marker{content:'+';color:#ff0000;font-size:12px}</style>"
            + "<details><summary>Title<div>Subtitle</div></summary></details>", 400D);

        HtmlRenderText[] texts = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().ToArray();
        HtmlRenderText marker = Assert.Single(texts, text => text.Text == "+"), title = Assert.Single(texts, text => text.Text == "Title");
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), marker.Color);
        Assert.Equal(12D, marker.Font.Size, 2);
        Assert.Equal(title.Y + title.Font.Size, marker.Y + marker.Font.Size, 1);
        Assert.InRange(Assert.Single(texts, text => text.Text == "Subtitle").Y - title.Y, 19D, 24D);
    }
}
