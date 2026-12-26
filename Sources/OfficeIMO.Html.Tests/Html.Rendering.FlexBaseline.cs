using OfficeIMO.Drawing;
using OfficeIMO.Html;
using System;
using System.Linq;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlRenderingTests {
    // "big" is 30px in a 40px line and "small" 10px in a 20px line. The row must also be as tall as the aligned items need.
    [Theory]
    [InlineData("align-items:baseline", "", "", true, 0)]
    [InlineData("align-items:first baseline", "", "", true, 0)]
    [InlineData("align-items:center", "align-self:baseline", "align-self:baseline", true, 0)]
    [InlineData("align-items:baseline", "", "padding-bottom:30px", true, 0)]
    [InlineData("align-items:baseline", "", "padding-top:25px", true, 0)]
    [InlineData("align-items:baseline;height:100px", "", "", true, 60)]
    [InlineData("align-items:baseline;flex-wrap:wrap-reverse;height:100px", "", "", true, 0)]
    [InlineData("align-items:baseline", "height:10px", "", true, 0)]
    [InlineData("align-items:flex-start", "", "align-self:baseline", false, 0)]
    [InlineData("align-items:baseline", "", "margin-bottom:auto", false, 0)]
    [InlineData("align-items:baseline;flex-direction:column", "", "", false, 0)]
    public void HtmlFlex_AlignsItemsToTheirBaseline(string container, string big, string small, bool aligned, int spaceBelow) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:300px 400px;margin:0}body,p{margin:0;font:10px/20px Arial}main{display:flex;" + container + "}.b{font-size:30px;line-height:40px;" + big
            + "}.s{" + small + "}</style><main><span class='b'>big</span><span class='s'>small</span></main><p>end</p>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        HtmlRenderText[] texts = EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).OfType<HtmlRenderText>().ToArray();
        HtmlRenderText Text(string word) => texts.Single(text => text.Text == word);
        double Baseline(string word) => Text(word).Y + Text(word).Font.Size;

        Assert.Equal(aligned, Math.Abs(Baseline("big") - Baseline("small")) < 0.01D);
        double smallBottom = Text("small").LayoutY + 20D + (small.StartsWith("padding-bottom", StringComparison.Ordinal) ? 30D : 0D);
        Assert.Equal(Math.Max(Text("big").LayoutY + 40D, smallBottom) + spaceBelow, Text("end").LayoutY, 3);
        Assert.DoesNotContain(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.FlexValueUnsupported);
    }

    [Theory]
    [InlineData("<main style='display:flex;align-items:baseline;flex-wrap:wrap-reverse;height:100px'><b>big</b><i style='writing-mode:vertical-rl;height:50px'></i></main>")]
    [InlineData("<p>x<b style='display:inline-block;height:10px'>big</b><i style='display:inline-block;height:50px'></i></p>")]
    public void HtmlBaselines_BoxesWithoutTextStandOnTheBaselineOfOverflowingOrReversedText(string content) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>@page{size:300px 400px;margin:0}body,p{margin:0;font:10px/20px Arial}b{font:30px/40px Arial}i{width:20px;background:#ff0000}</style>" + content,
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).ToArray();
        HtmlRenderText big = visuals.OfType<HtmlRenderText>().Single(text => text.Text == "big");
        HtmlRenderVisual box = visuals.OfType<HtmlRenderShape>().Single(shape => shape.Shape.FillColor == OfficeColor.Red);

        Assert.Equal(big.Y + big.Font.Size, box.Y + box.Height, 3);
    }
}
