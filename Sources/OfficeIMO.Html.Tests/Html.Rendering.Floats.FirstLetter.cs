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

    [Fact]
    public void HtmlFloat_FirstLetterAndTheLineBesideItAreBothIndented() {
        // text-indent inherits into the letter's own box, so browsers indent the letter and the first line beside it.
        const string css = "p::first-letter{float:left;font-size:48px;line-height:40px}";
        IReadOnlyList<HtmlRenderText> plain = RenderDropCap(css, "<p>" + DropCapText + "</p>");
        IReadOnlyList<HtmlRenderText> indented = RenderDropCap(css + "p{text-indent:20px}", "<p>" + DropCapText + "</p>");

        static double Left(IReadOnlyList<HtmlRenderText> text, bool letter) => text
            .Where(item => letter == (item.Font.Size == 48D)).GroupBy(item => item.Y).OrderBy(line => line.Key).First().Min(item => item.X);
        Assert.Equal(Left(plain, letter: true) + 20D, Left(indented, letter: true), 3);
        Assert.Equal(Left(plain, letter: false) + 40D, Left(indented, letter: false), 3);
    }

    [Fact]
    public void HtmlFloat_FormattingContextInAColumnAvoidsTheLetterAboveIt() {
        IReadOnlyList<HtmlRenderText> text = RenderDropCap(
            "p::first-letter{float:left;font-size:48px;line-height:40px}.c{columns:2;column-gap:0;column-fill:auto;height:200px}.r{display:flow-root}",
            "<div class='c'><p>Of</p><div class='r'>next</div></div>");

        HtmlRenderText letter = Assert.Single(text, item => item.Text == "O");
        HtmlRenderText next = Assert.Single(text, item => item.Text == "next");
        Assert.True(next.X >= letter.X + letter.Width - 0.01D || next.Y >= letter.Y + 40D);
    }

    [Fact]
    public void HtmlFloat_FirstLetterKeepsTheOpacityOfItsInlineElement() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>p::first-letter{float:left;font-size:48px}</style><p><span style='opacity:0.25'>Faded text</span></p>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 240D });

        HtmlRenderEffectGroup faded = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderEffectGroup>(),
            item => item.Opacity == 0.25D);
        Assert.Contains(EnumerateRenderVisuals(faded.Visuals).OfType<HtmlRenderText>(), item => item.Text == "F");
    }

    [Theory]
    [InlineData("word-spacing:60px;width:200px", "", "A B C D E F")]
    // The letter fills the paragraph, so the first line starts below it at full width.
    [InlineData("width:200px", "padding-right:180px", "<span>A</span> one two three")]
    [InlineData("width:200px;overflow-wrap:anywhere", "padding-right:200px", "A one two three")]
    // Each half of the first word fits beside the letter, but the whole word does not and starts below it.
    [InlineData("width:150px", "padding-right:60px", "Aabcd<span>efgh</span> ij kl")]
    // The first word breaks after a hyphen beside the letter.
    [InlineData("width:150px", "padding-right:60px", "Aabc-1abc-1abc-1 de")]
    public void HtmlFloat_FirstLineStyleCoversExactlyThatLine(string paragraph, string letter, string content) {
        HtmlRenderText[] body = RenderDropCap("p::first-letter{float:left;font-size:48px;line-height:40px;" + letter
            + "}p::first-line{color:#0000cc}p{" + paragraph + "}", "<p>" + content + "</p>").Where(item => item.Font.Size != 48D).ToArray();
        double firstLine = body.Min(item => item.Y);

        Assert.All(body, item => Assert.Equal(item.Y == firstLine, item.Color == OfficeColor.FromRgb(0, 0, 0xCC)));
    }

    [Fact]
    public void HtmlFloat_SpaceAfterTheFirstLetterDoesNotWidenAShrunkBlock() {
        static double Width(string content) => EnumerateRenderVisuals(HtmlRenderTestDriver.Render(
                "<!DOCTYPE html><style>div{float:left;background:#ffcc66}div::first-letter{float:left;font-size:48px}</style><div>" + content + "</div>",
                new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 400D }).Pages[0].Scene)
            .OfType<HtmlRenderShape>().Single(item => item.Shape.FillColor == OfficeColor.FromRgb(0xFF, 0xCC, 0x66)).Width;

        Assert.Equal(Width("AB"), Width("A B"), 3);
        Assert.Equal(Width("AB"), Width("<span>A</span> B"), 3);
    }

    [Fact]
    public void HtmlFloat_FirstLetterBoxIgnoresTheLineHeightOfItsInlineElement() {
        (HtmlRenderShape box, _) = RenderInlineLetter("line-height:100px");
        Assert.Equal(60D, box.Height, 3);
    }

    [Fact]
    public void HtmlFloat_RelativeOffsetMovesTheFirstLetterWithItsBox() {
        (HtmlRenderShape box, HtmlRenderText letter) = RenderInlineLetter("color:red");
        (HtmlRenderShape movedBox, HtmlRenderText movedLetter) = RenderInlineLetter("color:red;position:relative;left:15px;top:10px");

        Assert.Equal(box.X + 15D, movedBox.X, 3);
        Assert.Equal(box.Y + 10D, movedBox.Y, 3);
        Assert.Equal(letter.X + 15D, movedLetter.X, 3);
        Assert.Equal(letter.Y + 10D, movedLetter.Y, 3);
    }

    private static (HtmlRenderShape Box, HtmlRenderText Letter) RenderInlineLetter(string inlineStyle) {
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 240D, Margins = HtmlRenderMargins.All(0D) };
        options.Fonts.Add("LetterFace", File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-Regular.ttf")));
        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(HtmlRenderTestDriver.Render(
            "<!DOCTYPE html><style>body{margin:0;font:16px/20px LetterFace}p{margin:0}p::first-letter{float:left;font-size:48px;line-height:60px;background:#ffcc66}</style>"
                + "<p><span style='" + inlineStyle + "'>Once</span> upon a time</p>", options).Pages[0].Scene).ToArray();
        return (Assert.Single(visuals.OfType<HtmlRenderShape>(), item => item.Shape.FillColor == OfficeColor.FromRgb(0xFF, 0xCC, 0x66)),
            Assert.Single(visuals.OfType<HtmlRenderText>(), item => item.Text == "O"));
    }
}
