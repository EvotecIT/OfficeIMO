using OfficeIMO.Html;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlBlockFloatTests {
    [Theory]
    [InlineData("", 200, 30)]
    [InlineData("padding-top:1px", 200, 200)]
    [InlineData("padding-top:1px", 10, 30)]
    public void ClearanceAccountsForWhetherTheTopMarginMovesTheFloat(string parent, int margin, int offset) {
        var text = Text($"<div style='{parent}'><div><div style='float:left;width:60px;height:30px'>Float</div></div>" +
            $"<div style='clear:left;margin-top:{margin}px'>Below</div></div>");
        double start = Assert.Single(text, t => t.Text == "Float").Y;
        Assert.Equal(start + offset, Assert.Single(text, t => t.Text == "Below").Y, 1);
    }

    [Fact]
    public void ClearanceUsesTopMarginCollapsedWithFirstChild() {
        var rendered = HtmlRenderTestDriver.Render(
            "<div style='padding-top:1px'><div style='float:left;width:40px;height:30px'></div>" +
            "<div style='clear:left;margin-top:100px;background:blue'><div style='margin-top:-90px;height:20px'>Below</div></div></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 120, ViewportHeight = 100, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(70, 25).R);
        Assert.Equal(0, raster.GetPixel(70, 35).R);
        var below = Assert.Single(Flatten(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), t => t.Text == "Below");
        Assert.Equal(0D, below.X, 3);
    }

    [Fact]
    public void IndependentBlockBelowFloatUsesFullWidthAtItsBorderPosition() {
        var text = Text("<div style='padding-top:1px'><div style='float:left;width:40px;height:60px'>Float</div>" +
            "<div style='display:flow-root;clear:left;width:100px;margin-top:100px'>Below</div></div>");
        var below = Assert.Single(text, t => t.Text == "Below");
        Assert.Equal(0D, below.X, 3);
        Assert.Equal(101D, below.Y, 1);
    }

    [Fact]
    public void FloatsBesideEachOtherConsumeTheLayoutWorkBudget() {
        // Each float has to find its place beside all the earlier ones, which still stand next to it.
        string tall = "<div style='float:left;width:1px;height:1000px;background:red'></div>";
        var options = new HtmlRenderOptions { MaxLayoutOperations = 60_000 };

        var error = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlRenderTestDriver.Render(string.Concat(Enumerable.Repeat(tall, 400)), options));

        Assert.Equal(nameof(HtmlRenderOptions.MaxLayoutOperations), error.LimitName);
        Assert.Contains("inline float placement scans", error.Message);
    }

    [Theory]
    [InlineData("margin-left:40px", "float:left;width:40px", 40D)]
    [InlineData("margin-left:40px", "float:left;width:40px;margin-left:-40px", 40D)]
    [InlineData("", "float:left;width:40px", 40D)]
    public void FloatAndFollowingBlockShareFirstLine(string body, string label, double expectedX) {
        var text = Text("<span style='" + label + "'>Label</span><div style='" + body + "'>Body</div>");
        var number = Assert.Single(text, t => t.Text == "Label");
        var main = Assert.Single(text, t => t.Text == "Body");
        Assert.Equal(number.Y, main.Y, 3);
        Assert.Equal(expectedX, main.X, 3);
    }

    [Theory]
    [InlineData("left", 60D)]
    [InlineData("right", 40D)]
    [InlineData("both", 60D)]
    public void ClearBlockAdvancesPastRequestedFloatSide(string clear, double expectedY) {
        var text = Text("<div style='float:left;width:40px;height:60px'>Left</div><div style='float:right;width:40px;height:40px'>Right</div><div style='clear:" + clear + "'>Body</div>");
        Assert.Equal(expectedY, Assert.Single(text, t => t.Text == "Body").Y, 3);
    }

    [Fact]
    public void FloatInfluenceContinuesAcrossNestedAndFollowingBlocks() {
        var text = Text("<div style='float:left;width:40px;height:40px'>Label</div><section><div>First</div></section><div>Second</div><div>Third</div>");
        Assert.Equal(40D, Assert.Single(text, t => t.Text == "First").X, 3);
        Assert.Equal(40D, Assert.Single(text, t => t.Text == "Second").X, 3);
        Assert.Equal(0D, Assert.Single(text, t => t.Text == "Third").X, 3);
        Assert.Equal(40D, Assert.Single(text, t => t.Text == "Third").Y, 3);
    }

    [Theory]
    [InlineData("display:flow-root")]
    [InlineData("overflow:hidden")]
    public void IndependentBlockFitsBesideExternalFloat(string context) {
        var text = Text("<div style='float:left;width:40px;height:60px'>Label</div><div style='" + context + ";width:100px'>Body</div>");
        Assert.Equal(40D, Assert.Single(text, t => t.Text == "Body").X, 3);
        Assert.Equal(0D, Assert.Single(text, t => t.Text == "Body").Y, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FollowingBlockBackgroundDoesNotCoverTheFloat(bool paged) {
        var rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>@page{size:300px 100px;margin:0}</style><div><div style='float:left;width:40px;height:40px;background:red'></div><div style='height:40px;background:blue'>Body</div></div>"),
            new HtmlRenderOptions { SystemFontFallback = false, Mode = paged ? HtmlRenderMode.Paged : HtmlRenderMode.Continuous, ViewportWidth = 300, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(255, raster.GetPixel(10, 10).R);
        Assert.Equal(255, raster.GetPixel(100, 30).B);
    }

    [Fact]
    public void WideIndependentBlockMovesBelowTheFloat() {
        var text = Text("<div style='float:left;width:40px;height:60px'>Label</div><div style='display:flow-root;width:280px'>Body</div>");
        var body = Assert.Single(text, t => t.Text == "Body");
        Assert.Equal(0D, body.X, 3);
        Assert.Equal(60D, body.Y, 3);
    }

    [Fact]
    public void CollapsedSiblingMarginsUseTheActualFloatBand() {
        var text = Text("<div style='float:left;width:40px;height:60px'>Label</div><div style='margin-bottom:20px'>First</div><div style='margin-top:20px'>Second</div>");
        var second = Assert.Single(text, t => t.Text == "Second");
        Assert.Equal(40D, second.Y, 3);
        Assert.Equal(40D, second.X, 3);
    }

    [Fact]
    public void FloatPaintAndTextSurvivePageFragmentsWithoutRepeatingTheLabel() {
        var rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>@page{size:300px 100px;margin:0}</style><div style='font:10px Arial;line-height:20px'><div style='float:left;width:40px;height:140px;background:red'>Label</div><div style='height:140px;background:blue'>Body</div></div>"),
            new HtmlRenderOptions { SystemFontFallback = false, Mode = HtmlRenderMode.Paged, Margins = HtmlRenderMargins.All(0) });
        Assert.Equal(2, rendered.Pages.Count);
        Assert.Single(rendered.Pages.SelectMany(p => Flatten(p.Scene)).OfType<HtmlRenderText>(), t => t.Text == "Label");
        foreach (var page in rendered.Pages) {
            var raster = OfficeDrawingRasterRenderer.Render(page.CreateDrawing());
            Assert.Equal(255, raster.GetPixel(10, 30).R);
            Assert.Equal(255, raster.GetPixel(100, 30).B);
        }
    }

    [Fact]
    public void OutsideListMarkerDoesNotShiftTheFloatExclusionTwice() {
        var text = Text("<div style='float:left;width:40px;height:40px'>Label</div><ul style='margin:0;padding:0;list-style-position:outside'><li>Body words beside a float</li></ul>");
        var body = Assert.Single(text, t => t.Text.StartsWith("Body", StringComparison.Ordinal));
        Assert.Equal(40D, body.X, 3);
    }

    private static HtmlRenderText[] Text(string body) => HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
        "<div style='font:10px Arial;line-height:20px'>" + body + "</div>"),
        new HtmlRenderOptions { SystemFontFallback = false, Mode = HtmlRenderMode.Continuous, ViewportWidth = 300, Margins = HtmlRenderMargins.All(0) })
        .Pages.SelectMany(p => Flatten(p.Scene)).OfType<HtmlRenderText>().ToArray();

    private static IEnumerable<HtmlRenderVisual> Flatten(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (var visual in visuals) {
            yield return visual;
            IEnumerable<HtmlRenderVisual>? children = visual switch {
                HtmlRenderClipGroup g => g.Visuals,
                HtmlRenderPathClipGroup g => g.Visuals,
                HtmlRenderEffectGroup g => g.Visuals,
                HtmlRenderSemanticGroup g => g.Visuals,
                HtmlRenderLogicalTextGroup g => g.Visuals,
                _ => null
            };
            if (children != null) foreach (var child in Flatten(children)) yield return child;
        }
    }


    [Fact]
    public void ClearedDescendantUsesTheCorrectedFloatExclusionOrigin() {
        var rendered = HtmlRenderTestDriver.Render(
            "<style>@page{size:120px 100px;margin:0}</style><div style='padding-top:1px'><div style='float:left;width:40px;height:30px'></div>" +
            "<div style='clear:left;margin-top:100px'><div style='margin-top:-90px;padding-top:1px;height:40px'>" +
            "<div style='display:flow-root;width:100px;height:10px;background:blue'></div></div></div><div style='float:left;width:20px;height:60px'></div><div style='height:100px'></div></div>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, ViewportWidth = 120, ViewportHeight = 100, Margins = HtmlRenderMargins.All(0) });
        var raster = OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
        Assert.Equal(0, raster.GetPixel(70, 35).R);
        Assert.Equal(255, raster.GetPixel(70, 55).R);
    }
}
