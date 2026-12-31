using OfficeIMO.Html;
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

    // Text painted out of source order is joined again for copying and searching.
    [Theory]
    [InlineData("alpha <code>beta</code> gamma", "width:1px", "alpha beta gamma")]
    [InlineData("alpha <code>beta</code><br>gamma", "", "alpha beta gamma")]
    [InlineData("alpha <code>שלום</code> gamma", "width:1px", "alpha שלום gamma")]
    [InlineData("<code>beta</code>gamma", "width:1px;word-break:break-all", "betagamma")]
    public void HtmlRender_InlineText_JoinedLinesKeepTheSpaceTheyWrappedAt(string text, string style, string expected) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>code{padding:0 4px;background:#eee}</style><p style='" + style + "'>"
            + text + "</p>", TableGeometryOptions());

        Assert.True(HtmlRenderLogicalText.TryResolveSourceText(rendered.Pages[0].Scene, out string joined));
        Assert.Equal(expected, joined);
    }
}
