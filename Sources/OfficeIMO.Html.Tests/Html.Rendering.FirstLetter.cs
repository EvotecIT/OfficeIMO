using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlRender_FirstLetterRestoresOnlyItsOriginalZeroFontFragment() {
        const string content = "<style>p::first-letter{font-size:32px}</style>"
            + "<p style='margin:0;font-size:0;text-transform:capitalize'>Hidden "
            + "<span style='font-size:16px'>visible</span></p>";
        string html = FirstLetterSource(content);
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(document,
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, options: CreateInlineTransformOptions())).Document;
        HtmlRenderText[] text = FirstLetterText(rendered);

        Assert.Equal("HVisible", string.Concat(text.Select(item => item.Text)));
        Assert.Equal(32D, Assert.Single(text, item => item.Text == "H").Font.Size, 3);
        Assert.All(text.Where(item => item.Text != "H"), item => Assert.Equal(16D, item.Font.Size, 3));
        Assert.Equal(html, document.SourceHtml);
        rendered.ThrowIfLoss();
        AssertInlineTransformText(content, "HVisible");
    }

    [Theory]
    [InlineData("32px", "HVisible", 32D)]
    [InlineData("2rem", "HVisible", 32D)]
    [InlineData("200%", "Visible", 0D)]
    [InlineData("2em", "Visible", 0D)]
    [InlineData("0", "Visible", 0D)]
    public void HtmlRender_FirstLetterUsesItsEffectiveFontWithoutSelectingLaterText(string size, string expected, double restoredSize) {
        string content = "<style>p::first-letter{font-size:" + size + "}</style>"
            + "<p style='margin:0;font-size:0;text-transform:capitalize'>Hidden "
            + "<span style='font-size:16px'>visible</span></p>";
        HtmlRenderText[] text = FirstLetterText(RenderFirstLetter(content));

        Assert.Equal(expected, string.Concat(text.Select(item => item.Text)));
        if (restoredSize > 0D) Assert.Equal(restoredSize, Assert.Single(text, item => item.Text == "H").Font.Size, 3);
        Assert.All(text.Where(item => item.Text != "H"), item => Assert.Equal(16D, item.Font.Size, 3));
    }

    [Fact]
    public void HtmlRender_FirstLetterInheritsTheRestoredDescendantsFontAndColor() {
        const string content = "<style>p::first-letter{font-size:200%}</style>"
            + "<p style='margin:0;font-size:0;color:red'>"
            + "<span style='font-size:16px;color:blue'>Hello</span></p>";
        HtmlRenderText[] text = FirstLetterText(RenderFirstLetter(content));

        Assert.Equal(32D, Assert.Single(text, item => item.Text == "H").Font.Size, 3);
        Assert.All(text, item => Assert.Equal(OfficeColor.Blue, item.Color));
        Assert.Equal(16D, Assert.Single(text, item => item.Text == "ello").Font.Size, 3);
        AssertInlineTransformText(content, "Hello");
    }

    [Fact]
    public void HtmlRender_FirstLetterWithoutSpecifiedFontRetainsTheDescendantsFont() {
        const string content = "<style>p::first-letter{color:blue}</style>"
            + "<p style='margin:0;font-size:0'><span style='font-size:16px'>Hello</span></p>";
        HtmlRenderText[] text = FirstLetterText(RenderFirstLetter(content));

        Assert.Equal(16D, Assert.Single(text, item => item.Text == "H").Font.Size, 3);
        Assert.Equal(OfficeColor.Blue, Assert.Single(text, item => item.Text == "H").Color);
        Assert.Equal("Hello", string.Concat(text.Select(item => item.Text)));
    }

    [Fact]
    public void HtmlRender_FirstLetterRestoresZeroFontGeneratedBeforeText() {
        const string content = "<style>p::before{content:'Hidden ';font-size:0}"
            + "p::first-letter{font-size:32px}</style>"
            + "<p style='margin:0;text-transform:capitalize'>visible</p>";
        HtmlRenderText[] text = FirstLetterText(RenderFirstLetter(content));

        Assert.Equal("HVisible", string.Concat(text.Select(item => item.Text)));
        Assert.Equal(32D, Assert.Single(text, item => item.Text == "H").Font.Size, 3);
        Assert.All(text.Where(item => item.Text != "H"), item => Assert.Equal(16D, item.Font.Size, 3));
        AssertInlineTransformText(content, "HVisible");
    }

    [Theory]
    [InlineData("display:inline-block", "Hidden ", "Visible")]
    [InlineData("display:inline-block", "Hidden", "visible")]
    [InlineData("display:inline-block;width:min-content", "Hidden ", "Visible")]
    [InlineData("display:inline-block;width:min-content", "Hidden\u00a0", "Visible")]
    [InlineData("display:inline-block;width:max-content", "Hidden ", "Visible")]
    [InlineData("display:inline-block;width:fit-content", "Hidden ", "Visible")]
    public void HtmlRender_FirstLetterIntrinsicSizingMatchesTheRestoredPaintAndFollowingText(string sizing, string hidden, string visible) {
        string wrapper = "<style>#box{margin:0;font-size:0;background:yellow;" + sizing + "}</style>";
        string actual = wrapper + "<style>#box::first-letter{font-size:32px}</style>"
            + "<p id='box' style='text-transform:capitalize'>" + hidden
            + "<span style='font-size:16px'>visible</span></p><span>after</span>";
        // The suppressed source space permits wrapping without advancing. At
        // min-content width, an explicit break supplies the independent control.
        string expectedBreak = sizing.Contains("width:min-content") && hidden.EndsWith(" ", StringComparison.Ordinal)
            ? "<br>"
            : string.Empty;
        string expected = wrapper + "<p id='box'><span style='font-size:32px'>H</span>"
            + expectedBreak + "<span style='font-size:16px'>" + visible + "</span></p><span>after</span>";
        HtmlRenderVisual[] actualVisuals = EnumerateTextOverflowVisuals(RenderFirstLetter(actual).Pages[0].Scene).ToArray();
        HtmlRenderVisual[] expectedVisuals = EnumerateTextOverflowVisuals(RenderFirstLetter(expected).Pages[0].Scene).ToArray();
        HtmlRenderShape actualBox = Assert.Single(actualVisuals.OfType<HtmlRenderShape>(), item => item.Source == "p#box");
        HtmlRenderShape expectedBox = Assert.Single(expectedVisuals.OfType<HtmlRenderShape>(), item => item.Source == "p#box");
        HtmlRenderText actualFollowing = Assert.Single(actualVisuals.OfType<HtmlRenderText>(), item => item.Text == "after");
        HtmlRenderText expectedFollowing = Assert.Single(expectedVisuals.OfType<HtmlRenderText>(), item => item.Text == "after");

        Assert.Equal(expectedBox.Width, actualBox.Width, 6);
        Assert.Equal(expectedBox.Height, actualBox.Height, 6);
        Assert.Equal(expectedFollowing.X, actualFollowing.X, 6);
        Assert.Equal(expectedFollowing.Y, actualFollowing.Y, 6);
    }

    [Theory]
    [InlineData("<br>")]
    [InlineData("<span style='display:inline-block;width:1px;height:1px'></span>")]
    public void HtmlRender_FirstLetterDoesNotSelectTextAfterTheFirstLineWasBlocked(string prefix) {
        string content = "<p id='box' style='margin:0;display:inline-block;background:yellow'>" + prefix + "Hello</p>";
        HtmlRenderDocument rendered = RenderFirstLetter("<style>p::first-letter{font-size:32px}</style>" + content);
        HtmlRenderDocument control = RenderFirstLetter(content);
        HtmlRenderText[] text = FirstLetterText(rendered);
        HtmlRenderShape actualBox = Assert.Single(EnumerateTextOverflowVisuals(rendered.Pages[0].Scene)
            .OfType<HtmlRenderShape>(), item => item.Source == "p#box");
        HtmlRenderShape controlBox = Assert.Single(EnumerateTextOverflowVisuals(control.Pages[0].Scene)
            .OfType<HtmlRenderShape>(), item => item.Source == "p#box");

        Assert.Equal("Hello", string.Concat(text.Select(item => item.Text)));
        Assert.All(text, item => Assert.Equal(16D, item.Font.Size, 3));
        Assert.Equal(controlBox.Width, actualBox.Width, 6);
        Assert.Equal(controlBox.Height, actualBox.Height, 6);
    }

    [Fact]
    public void HtmlRender_NonbreakingSpaceRetainsUnbrokenMinContentAndPaint() {
        const string wrapper = "<style>#box{margin:0;display:inline-block;width:min-content;background:yellow}</style>";
        const string content = "<p id='box'>A\u00a0B</p><span>after</span>";
        HtmlRenderDocument rendered = RenderFirstLetter(wrapper + content);
        HtmlRenderDocument control = RenderFirstLetter(wrapper
            + "<p id='box' style='white-space:nowrap'>A\u00a0B</p><span>after</span>");
        HtmlRenderDocument ordinarySpace = RenderFirstLetter(wrapper
            + "<p id='box'>A B</p><span>after</span>");
        HtmlRenderVisual[] actualVisuals = EnumerateTextOverflowVisuals(rendered.Pages[0].Scene).ToArray();
        HtmlRenderVisual[] controlVisuals = EnumerateTextOverflowVisuals(control.Pages[0].Scene).ToArray();
        HtmlRenderShape actualBox = Assert.Single(actualVisuals.OfType<HtmlRenderShape>(), item => item.Source == "p#box");
        HtmlRenderShape controlBox = Assert.Single(controlVisuals.OfType<HtmlRenderShape>(), item => item.Source == "p#box");
        HtmlRenderShape spaceBox = Assert.Single(EnumerateTextOverflowVisuals(ordinarySpace.Pages[0].Scene)
            .OfType<HtmlRenderShape>(), item => item.Source == "p#box");
        HtmlRenderText actualFollowing = Assert.Single(actualVisuals.OfType<HtmlRenderText>(), item => item.Text == "after");
        HtmlRenderText controlFollowing = Assert.Single(controlVisuals.OfType<HtmlRenderText>(), item => item.Text == "after");

        Assert.Equal(controlBox.Width, actualBox.Width, 6);
        Assert.Equal(controlBox.Height, actualBox.Height, 6);
        Assert.Equal(controlFollowing.X, actualFollowing.X, 6);
        Assert.Equal(controlFollowing.Y, actualFollowing.Y, 6);
        Assert.True(actualBox.Width > spaceBox.Width);
        Assert.True(actualBox.Height < spaceBox.Height);
        Assert.Contains(FirstLetterText(rendered), item => item.Text == "A\u00a0B");
        rendered.ThrowIfLoss();
        AssertInlineTransformText(wrapper + content, "A\u00a0Bafter");
    }

    // Expected styles as Chromium paints them.
    [Theory]
    [InlineData("p::first-letter{color:red}", "<em>Once</em> upon", 16D, OfficeFontStyle.Italic, "red")]
    [InlineData("p::first-line{color:blue;font-weight:bold}p::first-letter{font-size:200%}", "Once upon", 32D, OfficeFontStyle.Bold, "blue")]
    [InlineData("p::first-line{font-size:20px}p::first-letter{font-size:2em}", "Once upon", 40D, OfficeFontStyle.Regular, "black")]
    [InlineData("p::first-line{color:blue}p::first-letter{float:left;font-size:30px}", "<em style='color:red'>Once</em> upon", 30D, OfficeFontStyle.Italic, "red")]
    [InlineData("p::before{content:'Oh ';color:red;font-style:italic}p::first-line{color:blue;font-weight:bold}p::first-letter{font-size:30px}",
        "once", 30D, OfficeFontStyle.Bold | OfficeFontStyle.Italic, "red")]
    public void HtmlRender_FirstLetterInheritsFromTheFirstLineAndItsInlineElement(string css, string body, double size,
        OfficeFontStyle style, string color) {
        HtmlRenderText letter = RenderDropCap(css, "<p>" + body + "</p>").First(item => item.Text.StartsWith("O", StringComparison.Ordinal));

        Assert.Equal("O", letter.Text);
        Assert.Equal(size, letter.Font.Size, 3);
        Assert.Equal(style, letter.Font.Style);
        Assert.True(OfficeColor.TryParse(color, out OfficeColor expected));
        Assert.Equal(expected, letter.Color);
    }

    [Fact]
    public void HtmlRender_FirstLineStyleLeavesTheStylesOfInlineElementsInPlace() {
        const string body = "<p>a <b>bold</b> <em>em</em> <span style='color:red;font-size:20px'>red</span> x<sup>2</sup> "
            + "<code>code</code> <a href='https://example.com'>link</a></p>";
        // On a one-line paragraph, styling the first line and styling the paragraph give the same text.
        IReadOnlyList<HtmlRenderText> firstLine = RenderDropCap("p::first-line{color:green}", body, WideDropCapOptions());
        IReadOnlyList<HtmlRenderText> paragraph = RenderDropCap("p{color:green}", body, WideDropCapOptions());

        static IEnumerable<object> Characters(IReadOnlyList<HtmlRenderText> text) => text.SelectMany(item =>
            item.Text.Where(character => !char.IsWhiteSpace(character)).Select(character =>
                (object)(character, item.Font.FamilyName, item.Font.Size, item.Font.Style, item.Color, Math.Round(item.Y, 3))));
        Assert.Equal(Characters(paragraph), Characters(firstLine));
        Assert.Equal(paragraph.Max(item => item.X + item.Width), firstLine.Max(item => item.X + item.Width), 3);
    }

    [Theory]
    [InlineData("font-weight:400", "font-weight:900", "<span style='font-weight:bolder'>text</span>", 900, 16D)]
    [InlineData("font-weight:700", "font-weight:400", "<b>text</b>", 700, 16D)]
    [InlineData("font-size:20px", "font-size:initial", "<small style='font-size:inherit'>text</small>", 400, 16D)]
    [InlineData("font-size:20px", "font-size:30px", "<small style='font-size:inherit'>text</small>", 400, 30D)]
    public void HtmlRender_ValuesRelativeToTheParentFollowTheFirstLine(string paragraph, string firstLine, string body, int weight, double size) {
        HtmlRenderText text = Assert.Single(RenderDropCap("p{" + paragraph + "}p::first-line{" + firstLine + "}", "<p>" + body + "</p>"));

        Assert.Equal(size, text.Font.Size, 2);
        Assert.Equal(weight, text.FontDescriptor.Weight);
    }

    [Fact]
    public void HtmlRender_SynthesizedSmallCapsKeepTheirSizeInTheFirstLineAndLetter() {
        const string caps = "p{font-size:20px;font-variant:small-caps}";
        double[] Sizes(string css) => RenderDropCap(caps + css, "<p>once Upon</p>").SelectMany(item =>
            item.Text.Where(character => character != ' ').Select(_ => Math.Round(item.Font.Size, 3))).ToArray();

        double[] expected = Sizes(string.Empty);
        Assert.Contains(14D, expected);
        Assert.Equal(expected, Sizes("p::first-line{color:blue}p::first-letter{color:red}"));
    }

    [Fact]
    public void HtmlRender_ShrunkBlockFitsAFirstLetterThatKeepsItsInlineStyle() {
        static double Width(string css) => EnumerateRenderVisuals(HtmlRenderTestDriver.Render(
                "<!DOCTYPE html><style>body{font:16px/20px Arial}div{float:left;background:#ffcc66}" + css + "</style><div><b>mmm</b></div>",
                WideDropCapOptions()).Pages[0].Scene)
            .OfType<HtmlRenderShape>().Single(item => item.Shape.FillColor == OfficeColor.FromRgb(0xFF, 0xCC, 0x66)).Width;

        Assert.Equal(Width(string.Empty), Width("div::first-letter{color:red}"), 3);
    }

    [Fact]
    public void HtmlRender_ShrunkBlockFitsASynthesizedSmallCapsFirstLetter() {
        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(HtmlRenderTestDriver.Render("<!DOCTYPE html><style>"
            + "div{float:left;background:#ffcc66;font:20px/40px Arial;font-variant:small-caps}div::first-letter{font-size:2em}</style><div>m</div>",
            WideDropCapOptions()).Pages[0].Scene).ToArray();
        HtmlRenderText letter = Assert.Single(visuals.OfType<HtmlRenderText>());

        Assert.Equal(28D, letter.Font.Size, 3);
        Assert.Equal(letter.TextAdvanceWidth!.Value, Assert.Single(visuals.OfType<HtmlRenderShape>(),
            item => item.Shape.FillColor == OfficeColor.FromRgb(0xFF, 0xCC, 0x66)).Width, 3);
    }

    private static HtmlRenderOptions WideDropCapOptions() =>
        new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 600D, Margins = HtmlRenderMargins.All(0D) };

    private static string FirstLetterSource(string content) =>
        "<!doctype html><style>html,body{margin:0;padding:0;font:16px/20px Pinned}</style>" + content;

    private static HtmlRenderDocument RenderFirstLetter(string content) =>
        HtmlRenderEngine.Render(HtmlConversionDocument.Parse(FirstLetterSource(content)),
            HtmlRenderRequest.Create(HtmlRenderIntentProfile.PrintPaged, options: CreateInlineTransformOptions())).Document;

    private static HtmlRenderText[] FirstLetterText(HtmlRenderDocument rendered) =>
        rendered.Pages.SelectMany(page => EnumerateTextOverflowVisuals(page.Scene)).OfType<HtmlRenderText>().ToArray();
}
