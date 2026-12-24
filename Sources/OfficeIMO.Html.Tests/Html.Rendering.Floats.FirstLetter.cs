using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private const string DropCapText = "Once upon a time there was a paragraph long enough to wrap beside its letter and then carry on below it.";

    private static IReadOnlyList<HtmlRenderText> RenderDropCap(string css, string body, HtmlRenderOptions? options = null) =>
        HtmlRenderTestDriver.Render("<!DOCTYPE html><style>body{margin:0;font:16px/20px Arial}p{margin:0}" + css + "</style>" + body,
                options ?? new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 240D, Margins = HtmlRenderMargins.All(0D) })
            .Pages.SelectMany(page => EnumerateRenderVisuals(page.Scene)).OfType<HtmlRenderText>()
            .Where(item => !string.IsNullOrWhiteSpace(item.Text)).ToList();

    [Theory]
    [InlineData("left")]
    [InlineData("right")]
    public void HtmlFloat_FirstLetterLetsTheFirstLinesWrapBesideIt(string side) {
        IReadOnlyList<HtmlRenderText> text = RenderDropCap(
            "p::first-letter{float:" + side + ";font-size:48px;line-height:40px}", "<p>" + DropCapText + "</p>");
        IReadOnlyList<HtmlRenderText> plain = RenderDropCap(string.Empty, "<p>" + DropCapText + "</p>");

        HtmlRenderText letter = Assert.Single(text, item => item.Font.Size == 48D);
        Assert.Equal("O", letter.Text);
        double[] lines = text.Where(item => item != letter).Select(item => item.Y).Distinct().OrderBy(y => y).ToArray();
        Assert.Equal(plain.Min(item => item.Y), lines[0], 3);

        // The 40px letter box spans exactly two 20px lines; the third runs the full width again.
        for (int line = 0; line < 3; line++) {
            HtmlRenderText[] items = text.Where(item => item != letter && Math.Abs(item.Y - lines[line]) < 0.01D).ToArray();
            if (side == "left") {
                if (line < 2) Assert.True(items.Min(item => item.X) >= letter.X + letter.Width - 0.01D);
                else Assert.Equal(0D, items.Min(item => item.X), 3);
            } else {
                Assert.Equal(0D, items.Min(item => item.X), 3);
                if (line < 2) Assert.True(items.Max(item => item.X + item.Width) <= letter.X + 0.01D);
            }
        }
    }

    [Fact]
    public void HtmlFloat_FirstLetterBoxKeepsItsSpacingAndBackground() {
        const string css = "p::first-letter{float:left;font-size:48px;line-height:40px;padding:3px 5px;margin-right:7px;background:#ffcc66}";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>body{margin:0;font:16px/20px Arial}p{margin:0}" + css + "</style><p>" + DropCapText + "</p>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 240D, Margins = HtmlRenderMargins.All(0D) });
        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();

        HtmlRenderShape box = Assert.Single(visuals.OfType<HtmlRenderShape>(),
            item => item.Shape.FillColor == OfficeColor.FromRgb(0xFF, 0xCC, 0x66));
        Assert.Equal(46D, box.Height, 3);
        HtmlRenderText letter = Assert.Single(visuals.OfType<HtmlRenderText>(), item => item.Text == "O");
        Assert.Equal(box.X + 5D, letter.X, 3);
        double textLeft = visuals.OfType<HtmlRenderText>().Where(item => item != letter && item.Y < 10D).Min(item => item.X);
        Assert.Equal(box.X + box.Width + 7D, textLeft, 3);
    }

    [Fact]
    public void HtmlFloat_FirstLetterAndItsLinesMoveToTheNextPageTogether() {
        const string css = "@page{size:240px 200px;margin:0}p::first-letter{float:left;font-size:48px;line-height:40px}";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>body{margin:0;font:16px/20px Arial}p{margin:0}" + css + "</style><div style='height:170px'></div><p>" + DropCapText + "</p>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(2, rendered.Pages.Count);
        Assert.DoesNotContain(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), item => item.Text.Trim().Length > 0);
        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[1].Scene).OfType<HtmlRenderText>(), item => item.Text == "O");
    }

    [Fact]
    public void HtmlFloat_FirstLineStyleEndsWithTheLineBesideAFloatedFirstLetter() {
        IReadOnlyList<HtmlRenderText> text = RenderDropCap(
            "p::first-letter{float:left;font-size:48px;line-height:40px}p::first-line{color:#0000cc}", "<p>" + DropCapText + "</p>");
        HtmlRenderText[] body = text.Where(item => item.Font.Size != 48D).ToArray();
        double firstLine = body.Min(item => item.Y);

        Assert.All(body, item => Assert.Equal(item.Y == firstLine, item.Color == OfficeColor.FromRgb(0, 0, 0xCC)));
    }
}
