using OfficeIMO.Html;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // Placement measured in a browser with the same fixed-size boxes.
    [Theory]
    [InlineData(200, 140D, 90D, 80D, 120D)]
    [InlineData(75, 15D, 25D, 15D, 60D)]
    public void HtmlRender_InlineText_RightToLeftBoxStartsWithItsRightEdge(int width, double firstX, double secondX,
        double endX, double endWidth) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(TableGeometrySource("<div style='direction:rtl;width:" + width + "px'>"
            + "<span id='box' style='padding-left:10px;padding-right:20px;background:lime'>" + InlineEdgeAtoms + "</span></div>"), TableGeometryOptions());

        Assert.Equal(firstX, TableGeometryShape(rendered, "span#a").X, 3);
        Assert.Equal(secondX, TableGeometryShape(rendered, "span#b").X, 3);
        HtmlRenderShape end = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>().Last(shape => shape.Source == "span#box");
        Assert.Equal(endX, end.X, 3);
        Assert.Equal(endWidth, end.Width, 3);
        rendered.ThrowIfLoss();
    }

    [Theory]
    [InlineData("", "one two three four five six seven eight nine ten")]
    [InlineData("<div style='float:left;width:70px;height:12px'></div>", "one two three four five six seven eight nine ten")]
    [InlineData("", "one <span style='float:left;width:70px;height:12px'></span>two three four five six seven eight nine ten")]
    [InlineData("", "one two <em>three four</em> five <em>six</em> seven eight nine ten")]
    [InlineData("<div style='float:left;width:70px;height:12px'></div>", "one <b style='padding:0 6px'>two three</b> four five six seven eight nine ten")]
    public void HtmlRender_InlineText_FirstLineStyleCoversExactlyTheFirstLine(string before, string text) {
        for (int width = 150; width <= 260; width += 11) {
            HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>p{margin:0;font-size:10px;width:" + width
                + "px}p::first-line{font-size:18px}</style><div style='width:" + width + "px'>" + before + "<p>" + text + "</p></div>", TableGeometryOptions());
            HtmlRenderText[] words = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>()
                .Where(item => item.Text.Trim().Length > 0).ToArray();
            double firstLine = words.Min(word => word.LayoutY);

            Assert.All(words, word => Assert.Equal(word.LayoutY == firstLine ? 18D : 10D, word.Font.Size));
            Assert.Contains(words, word => word.LayoutY > firstLine);
        }
    }

    [Theory]
    [InlineData("text-transform:uppercase", "ONE TWO", 10D)]
    [InlineData("text-transform:capitalize", "One Two", 10D)]
    [InlineData("font-variant:small-caps", "ONE TWO", 7D)]
    public void HtmlRender_InlineText_FirstLineAppliesItsOwnLetterCase(string style, string expected, double size) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>p{font-size:10px}p::first-line{" + style
            + "}</style><p>one two<br>three four</p>", TableGeometryOptions());
        HtmlRenderText[] words = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().ToArray();

        double firstLine = words.Min(word => word.LayoutY);
        Assert.Equal(expected, string.Concat(words.Where(word => word.LayoutY == firstLine).Select(word => word.Text)));
        Assert.Equal(size, words[0].Font.Size);
        Assert.Equal("three four", string.Concat(words.Where(word => word.LayoutY > firstLine).Select(word => word.Text)));
    }

    // The text goes on beside the float it fits next to, and below a float that leaves too little room.
    [Theory]
    [InlineData("<span style='float:left;width:150px;height:60px'></span><span style='float:left;width:100px;height:60px'></span>a b c", 150D)]
    [InlineData("<span style='float:left;width:150px;height:60px'></span>introduction to it", 0D)]
    public void HtmlRender_InlineText_FirstLineUsesTheRoomBesideFloats(string text, double x) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>body,p{margin:0}p{font-size:10px;width:200px}p::first-line{font-size:12px}</style><p>"
            + text + "</p>", TableGeometryOptions());
        HtmlRenderText[] words = EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().ToArray();

        Assert.Equal(x, words[0].X, 3);
        Assert.All(words, word => Assert.Equal((words[0].LayoutY, 12D), (word.LayoutY, word.Font.Size)));
    }

    [Fact]
    public void HtmlRender_InlineText_FirstLineLowercaseFollowsTheWholeWord() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>p::first-line{text-transform:lowercase}</style><p>\u039f\u03a3<span>\u0391</span></p>",
            TableGeometryOptions());

        Assert.Equal("\u03bf\u03c3\u03b1", string.Concat(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().Select(word => word.Text)));
    }

    [Fact]
    public void HtmlRender_InlineText_FirstLineSmallCapitalsFillTheLine() {
        string Text(string css) => string.Concat(FirstLine("<style>p{margin:0;font-size:20px;width:100px;word-break:break-all}" + css
            + "</style><p>nnnnnnnnnnnnnnnnnnnnnnnnnnnnnn</p>"));

        Assert.Equal(Text("p{font-size:14px;text-transform:uppercase}").Length, Text("p::first-line{font-variant:small-caps}").Length);

        static IEnumerable<string> FirstLine(string html) {
            HtmlRenderText[] words = EnumerateRenderVisuals(HtmlRenderTestDriver.Render(html, TableGeometryOptions()).Pages[0].Scene).OfType<HtmlRenderText>().ToArray();
            return words.Where(word => word.LayoutY == words.Min(item => item.LayoutY)).Select(word => word.Text);
        }
    }

    // The font has a gap between lines, which belongs to the line box and not to the font's own box.
    [Theory]
    [InlineData("text-top", 2D)]
    [InlineData("text-bottom", -2D)]
    public void HtmlRender_InlineText_VerticalAlignCountsTheFontLineGap(string align, double expected) {
        HtmlRenderOptions options = NaturalLineOptions();
        options.Fonts.Add("GapFace", ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(900, -500, 200, 200, 'A', 'B'));
        HtmlRenderText[] words = EnumerateRenderVisuals(HtmlRenderTestDriver.Render(NaturalLineSource(
            "<div style='font:20px GapFace'>A<span style='vertical-align:" + align + "'>B</span></div>"), options).Pages[0].Scene).OfType<HtmlRenderText>().ToArray();

        Assert.Equal(expected, words[1].BaselineOffset - words[0].BaselineOffset, 3);
    }

    // The room of a box that only holds a direction mark stays beside the text.
    [Theory]
    [InlineData("{0}\u05e9\u05dc\u05d5\u05dd", 20D)]
    [InlineData("\u05e9\u05dc\u05d5\u05dd{0}", 0D)]
    public void HtmlRender_InlineText_RightToLeftBoxWithoutVisibleTextKeepsItsRoom(string text, double moved) {
        double Left(string box) => EnumerateRenderVisuals(HtmlRenderTestDriver.Render("<p dir='rtl' style='width:200px'>" + string.Format(text, box) + "</p>",
            TableGeometryOptions()).Pages[0].Scene).OfType<HtmlRenderText>().Min(word => word.X);

        Assert.Equal(moved, Left("\u200e") - Left("<span style='padding:0 10px'>\u200e</span>"), 3);
    }

    // Text painted out of source order is joined again for copying and searching.
    [Theory]
    [InlineData("alpha <code>beta</code> gamma", "width:1px", "alpha beta gamma")]
    [InlineData("alpha <code>beta</code><br>gamma", "", "alpha beta gamma")]
    [InlineData("alpha <code>שלום</code> gamma", "width:1px", "alpha שלום gamma")]
    [InlineData("<code>beta</code>gamma", "width:1px;word-break:break-all", "betagamma")]
    [InlineData("alpha<span style='display:inline-block'>beta</span><br>gamma", "", "alphabeta gamma")]
    [InlineData("alpha <span style='display:inline-block'>beta</span> gamma", "width:1px", "alpha beta gamma")]
    [InlineData("a b", "width:1px;white-space:break-spaces", "a b")]
    public void HtmlRender_InlineText_JoinedLinesKeepTheSpaceTheyWrappedAt(string text, string style, string expected) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>code{padding:0 4px;background:#eee}</style><p style='" + style + "'>"
            + text + "</p>", TableGeometryOptions());

        Assert.True(HtmlRenderLogicalText.TryResolveSourceText(rendered.Pages[0].Scene, out string joined));
        Assert.Equal(expected, joined);
    }
}
