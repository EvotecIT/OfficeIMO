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

    // The float has no room left on the page and moves to the next one, so the line keeps its whole width.
    [Fact]
    public void HtmlRender_InlineText_FirstLineIgnoresAFloatThatMovesToTheNextPage() {
        HtmlRenderOptions options = TableGeometryOptions();
        options.Mode = HtmlRenderMode.Paged;
        options.HonorCssPageRules = true;
        string[] First(string box) => FirstLineTexts("<style>@page{size:200px 200px;margin:0}body,p{margin:0;font-size:10px;line-height:10px;orphans:1;widows:1}"
            + "p::first-line{color:red}</style><div style='height:180px'></div><p>" + box + "one two three four five six seven eight nine ten eleven twelve thirteen</p>", options);

        Assert.Equal(string.Concat(First("")), string.Concat(First("<span style='float:left;width:100px;height:40px'></span>")));
    }

    [Fact]
    public void HtmlRender_InlineText_FirstLineSmallCapitalsMeasureAWordAcrossElements() {
        for (int width = 60; width <= 140; width += 5) {
            string First(string text) => string.Concat(FirstLineTexts("<style>p{margin:0;font-size:10px;width:" + width
                + "px}p::first-line{font-size:20px;font-variant:small-caps}</style><p>" + text + "</p>", TableGeometryOptions()));

            Assert.Equal(First("A nnnn n"), First("A nn<span>nn</span> n"));
        }
    }

    private static string[] FirstLineTexts(string html, HtmlRenderOptions options) {
        HtmlRenderText[] words = EnumerateRenderVisuals(HtmlRenderTestDriver.Render(html, options).Pages[0].Scene).OfType<HtmlRenderText>().ToArray();
        return words.Where(word => word.LayoutY == words.Min(item => item.LayoutY)).Select(word => word.Text).ToArray();
    }

    // Reordering puts the text after the box between its two parts, so the box is painted in two pieces around it.
    [Theory]
    [InlineData("ltr", "<span>A \u05d0\u05d1</span>\u05d2\u05d3")]
    [InlineData("rtl", "<span>\u05d0 AB</span>CD")]
    [InlineData("rtl", "<span>\u05d0 <i style='position:relative;top:-4px'>AB</i></span>CD")]
    public void HtmlRender_InlineText_SplitBoxLeavesTheTextBetweenItsPartsUncovered(string direction, string text) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>span{padding:0 10px;background:lime}</style><p dir='" + direction + "'>" + text + "</p>",
            TableGeometryOptions());
        HtmlRenderVisual[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene).ToArray();
        HtmlRenderText[] other = visuals.OfType<HtmlRenderText>().Where(item => "CD\u05d2\u05d3".Contains(item.Text[0])).ToArray();
        HtmlRenderShape[] parts = visuals.OfType<HtmlRenderShape>().Where(shape => shape.Source == "span").OrderBy(shape => shape.X).ToArray();

        Assert.Equal(2, parts.Length);
        Assert.Equal(other.Min(item => item.X), parts[0].X + parts[0].Width, 1);
        Assert.Equal(parts[1].X, other.Max(item => item.X + item.TextAdvanceWidth!.Value), 1);
    }

    // The line has room for one pair of edges, so repeating them on both parts is an approximation.
    [Theory]
    [InlineData("clone", 1)]
    [InlineData("slice", 0)]
    public void HtmlRender_InlineText_SplitBoxReportsRepeatedEdges(string value, int expected) {
        foreach (string html in new[] { "<style>span{", "<style>p::before{content:'A \u05d0\u05d1';" }) {
            HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html + "padding:0 10px;background:lime;box-decoration-break:" + value + "}</style><p>"
                + (html.Contains("span") ? "<span>A \u05d0\u05d1</span>" : "") + "\u05d2\u05d3</p>", TableGeometryOptions());

            Assert.Equal(expected, rendered.Diagnostics.Count(item => item.Code == HtmlRenderDiagnosticCodes.InlinePaintEffectUnsupported));
        }
    }

    [Theory]
    [InlineData("x y", "x y")]
    [InlineData("x", "\U0001D465")]
    public void HtmlRender_InlineText_FirstLineMathAutoUsesTextNodeBoundaries(string text, string expected) =>
        Assert.Equal(expected, string.Concat(FirstLineTexts("<style>p::first-line{text-transform:math-auto}</style><p>" + text + "</p>", TableGeometryOptions())));

    [Fact]
    public void HtmlRender_InlineText_SplitBoxKeepsItsPartsWhenTheTextBetweenMovesOverThem() {
        double[] Widths(string style) => EnumerateRenderVisuals(HtmlRenderTestDriver.Render("<style>span{padding:0 10px;background:lime}</style><p dir='rtl'><span>\u05d0 AB</span><b style='"
            + style + "'>CD</b></p>", TableGeometryOptions()).Pages[0].Scene).OfType<HtmlRenderShape>().Where(shape => shape.Source == "span")
            .Select(shape => Math.Round(shape.Width, 2)).OrderBy(width => width).ToArray();

        Assert.Equal(2, Widths("").Length);
        Assert.Equal(Widths(""), Widths("margin-left:-80px"));
    }

    [Fact]
    public void HtmlRender_InlineText_FirstLineIgnoresCollapsedSpaces() {
        for (int width = 60; width <= 160; width += 5) {
            string[] First(string text) => FirstLineTexts("<style>p{margin:0;font-size:10px;width:" + width
                + "px}p::first-line{color:red}</style><p>" + text + "</p>", TableGeometryOptions()).Where(word => word.Trim().Length > 0).ToArray();

            Assert.Equal(First("one <b>two</b> three four five six seven"), First("\n    one <b> two</b> three four five six seven"));
        }
    }

    [Fact]
    public void HtmlRender_InlineText_FirstLineLowercaseFollowsTheWholeWord() {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>p::first-line{text-transform:lowercase}</style><p>\u039f\u03a3<span>\u0391</span></p>",
            TableGeometryOptions());

        Assert.Equal("\u03bf\u03c3\u03b1", string.Concat(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>().Select(word => word.Text)));
    }

    [Fact]
    public void HtmlRender_InlineText_FirstLineSmallCapitalsFillTheLine() {
        string Text(string css) => string.Concat(FirstLineTexts("<style>p{margin:0;font-size:20px;width:100px;word-break:break-all}" + css
            + "</style><p>nnnnnnnnnnnnnnnnnnnnnnnnnnnnnn</p>", TableGeometryOptions()));

        Assert.Equal(Text("p{font-size:14px;text-transform:uppercase}").Length, Text("p::first-line{font-variant:small-caps}").Length);
    }

    // The font has a gap between lines, which belongs to the line box and not to the font's own box.
    [Theory]
    [InlineData("text-top", 2D)]
    [InlineData("text-bottom", -2D)]
    [InlineData("text-top;line-height:11px", -8.5D)]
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

    [Theory]
    [InlineData(null)]
    [InlineData(1)]
    public void HtmlRender_InlineText_SpaceAfterAnInlineTableSurvivesPackedRows(int? threshold) {
        HtmlRenderOptions options = TableGeometryOptions();
        options.Mode = HtmlRenderMode.Paged;
        options.PackedTableRowThreshold = threshold;
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<div>alpha <table style='display:inline-table'><tr><td>beta</td></tr></table><br>gamma</div>", options);

        Assert.True(HtmlRenderLogicalText.TryResolveSourceText(rendered.Pages[0].Scene, out string joined));
        Assert.Equal("alpha beta gamma", joined);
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
