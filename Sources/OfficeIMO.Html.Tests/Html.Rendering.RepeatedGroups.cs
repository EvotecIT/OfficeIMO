using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public sealed class HtmlRenderingRepeatedGroupsTests {
    [Fact]
    public void RepeatedPatternTilesShareOneFormAndPaintEveryTile() {
        const string html = "<style>@page{size:400px 400px;margin:0}body{margin:0}svg{display:block}</style>"
            + "<svg width='400' height='400'><defs><pattern id='p' width='40' height='40' patternUnits='userSpaceOnUse'>"
            + "<rect width='40' height='40' fill='#ff0'/><rect width='20' height='40' fill='#00f'/></pattern></defs>"
            + "<rect x='40' y='40' width='320' height='320' fill='url(#p)'/></svg>";

        byte[] pdf = HtmlConversionDocument.Parse(html).ToPdf().ToBytes();

        // One form for the 64 tiles and one for the shape around them.
        Assert.InRange(Regex.Matches(Encoding.ASCII.GetString(pdf), "/S /Transparency").Count, 1, 2);
        OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(
            PdfCore.PdfReadDocument.Open(pdf).Pages[0].ToDrawing(), scale: 4D / 3D, background: OfficeColor.White);
        for (int y = 60; y < 360; y += 40) {
            for (int x = 40; x < 360; x += 40) {
                Assert.Equal(OfficeColor.Blue, page.GetPixel(x + 10, y));
                Assert.Equal(OfficeColor.Yellow, page.GetPixel(x + 30, y));
            }
        }
        Assert.Equal(OfficeColor.White, page.GetPixel(30, 200));
        Assert.Equal(OfficeColor.White, page.GetPixel(370, 200));
    }

    [Fact]
    public void MovingNestedGroupsInOneStepMatchesMovingThemStepByStep() {
        HtmlRenderVisual Box(double x, int order) => new HtmlRenderLayoutBox(x, 7.3D, 11D, 13D, order, "box");
        var effect = new HtmlRenderEffectGroup(3.1D, 5.7D, 40D, 30D, OfficeTransform.RotateDegrees(30D, 12D, 9D), 0.5D,
            new[] { Box(21D, 4), Box(4.2D, 2) }, 3, "effect", layoutY: 2.5D,
            effects: new HtmlRenderGroupEffects { BlendMode = OfficeBlendMode.Multiply, Mask = new[] { Box(5D, 0) } });
        HtmlRenderVisual group = new HtmlRenderLogicalTextGroup("text", 1.9D, 2.3D, 50D, 40D, new[] { effect, Box(8D, 1) }, 6, "text",
            layoutY: 1.1D, layoutHeight: 20D, logicalScope: new HtmlRenderLogicalTextScope(), isFlowAnchor: true) { ExtractsAtPaintBounds = true }
            .WithStackingContext(new HtmlRenderStackingContext(1, 2));
        var offsets = new[] { new HtmlRenderOffset(0.1D, 0.7D, false), new HtmlRenderOffset(33.3D, -4.9D, true), new HtmlRenderOffset(-7.7D, 12.1D, false) };

        HtmlRenderVisual stepped = group;
        foreach (HtmlRenderOffset offset in offsets) stepped = offset.Apply(stepped, 9);

        AssertSame(stepped, group.TranslateThrough(offsets, 9));
    }

    private static void AssertSame(HtmlRenderVisual expected, HtmlRenderVisual actual) {
        Assert.IsType(expected.GetType(), actual);
        Assert.Equal((expected.X, expected.Y, expected.Width, expected.Height), (actual.X, actual.Y, actual.Width, actual.Height));
        Assert.Equal((expected.LayoutY, expected.LayoutHeight, expected.PaintOrder, expected.Source), (actual.LayoutY, actual.LayoutHeight, actual.PaintOrder, actual.Source));
        Assert.Same(expected.StackingContext, actual.StackingContext);
        if (expected is HtmlRenderEffectGroup expectedEffect && actual is HtmlRenderEffectGroup actualEffect) {
            Assert.Equal((expectedEffect.Transform, expectedEffect.Opacity), (actualEffect.Transform, actualEffect.Opacity));
            Assert.Equal(expectedEffect.Effects?.BlendMode, actualEffect.Effects?.BlendMode);
            Assert.Equal(expectedEffect.Effects?.Mask?.Count, actualEffect.Effects?.Mask?.Count);
            for (int index = 0; index < (expectedEffect.Effects?.Mask?.Count ?? 0); index++) AssertSame(expectedEffect.Effects!.Mask![index], actualEffect.Effects!.Mask![index]);
        }
        if (expected is HtmlRenderLogicalTextGroup expectedText && actual is HtmlRenderLogicalTextGroup actualText) {
            Assert.Equal((expectedText.Text, expectedText.IsFlowAnchor, expectedText.ExtractsAtPaintBounds), (actualText.Text, actualText.IsFlowAnchor, actualText.ExtractsAtPaintBounds));
            Assert.Same(expectedText.LogicalScope, actualText.LogicalScope);
        }
        Assert.Equal(expected.PaintChildren?.Count, actual.PaintChildren?.Count);
        for (int index = 0; index < (expected.PaintChildren?.Count ?? 0); index++) AssertSame(expected.PaintChildren![index], actual.PaintChildren![index]);
    }
}
