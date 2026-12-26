using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlVerticalTextTests {
    public static TheoryData<string, string> Containers() {
        var data = new TheoryData<string, string>();
        foreach (string mode in new[] { "vertical-rl", "vertical-lr", "sideways-rl", "sideways-lr" }) {
            data.Add(mode, "<div style='display:flex'>{0}<p>after</p></div>");
            data.Add(mode, "<div style='display:grid;grid-template-columns:auto 1fr'>{0}<p>after</p></div>");
            data.Add(mode, "<div style='float:left'>{0}</div>");
            data.Add(mode, "<table><tr><td>{0}</td><td>after</td></tr></table>");
            data.Add(mode, "before <div style='display:inline-block'>{0}</div> after");
            data.Add(mode, "{0}");
        }
        return data;
    }

    [Theory]
    [MemberData(nameof(Containers))]
    public void HtmlRender_ParagraphsOfAVerticalBoxStandBesideEachOtherInsideTheBox(string mode, string container) {
        string box = "<div id='box' style='writing-mode:" + mode + ";height:120px;background:red'>"
            + "<p style='margin:8px'>Alpha</p><p style='margin:8px'>Beta</p></div>";
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(string.Format(container, box)));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle bounds = Assert.Single(painted, item => item.Visual is HtmlRenderShape { Source: "div#box" } shape
            && shape.Shape.FillColor == OfficeColor.Red).Bounds;
        OfficeRectangle alpha = TextBounds(painted, "Alpha"), beta = TextBounds(painted, "Beta");

        foreach (OfficeRectangle text in new[] { alpha, beta }) {
            Assert.InRange(text.Left, bounds.Left - 0.5D, bounds.Right);
            Assert.InRange(text.Right, bounds.Left, bounds.Right + 0.5D);
            Assert.InRange(text.Top, bounds.Top - 0.5D, bounds.Bottom);
            Assert.InRange(text.Bottom, bounds.Top, bounds.Bottom + 0.5D);
        }
        Assert.True(mode.EndsWith("rl", StringComparison.Ordinal) ? beta.Right <= alpha.Left : alpha.Right <= beta.Left);
        // Two lines and three margins, not the width of the horizontal text or of the page.
        Assert.InRange(bounds.Width, 40D, 80D);
        Assert.Equal(120D, bounds.Height, 1);
    }

    [Fact]
    public void HtmlRender_UprightLettersStandBelowEachOther() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:vertical-rl;text-orientation:upright;font-size:20px'>UPRIGHT</div>"));
        OfficeRectangle[] letters = Paint(rendered).Where(item => item.Visual is HtmlRenderText).Select(item => item.Bounds).ToArray();

        Assert.Equal(7, letters.Length);
        for (int index = 1; index < letters.Length; index++) {
            double step = (letters[index].Top + letters[index].Bottom - letters[index - 1].Top - letters[index - 1].Bottom) / 2D;
            Assert.InRange(step, 18D, 30D);
        }
    }

    [Theory]
    [InlineData("vertical-rl")]
    [InlineData("vertical-lr")]
    public void HtmlRender_SidewaysTextKeepsItsRuns(string mode) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:" + mode + ";text-orientation:sideways'>office<br>second</div>"));
        List<Painted> painted = Paint(rendered);

        Assert.Equal(new[] { "office", "second" }, painted.Select(item => (item.Visual as HtmlRenderText)?.Text).Where(text => !string.IsNullOrEmpty(text)));
        OfficeRectangle first = painted.Single(item => item.Visual is HtmlRenderText { Text: "office" }).Bounds;
        OfficeRectangle second = painted.Single(item => item.Visual is HtmlRenderText { Text: "second" }).Bounds;
        Assert.True(first.Height > first.Width);
        Assert.True(mode == "vertical-lr" ? first.Right <= second.Left + 0.5D : second.Right <= first.Left + 0.5D);
    }

    [Theory]
    [InlineData("", 1)]
    [InlineData("transform:rotate(180deg)", -1)]
    public void HtmlRender_VerticalHeaderCellTurnsItsText(string transform, int direction) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<table><tr><th style='writing-mode:vertical-rl;" + transform + "'>AB</th></tr><tr><td>1</td></tr></table>"));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle first = TextBounds(painted, "A"), second = TextBounds(painted, "B");

        Assert.Equal(direction, Math.Sign(second.Top - first.Top));
        Assert.Equal(first.Left, second.Left, 1);
    }

    [Theory]
    [InlineData("20px", true)]
    [InlineData("auto", false)]
    public void HtmlRender_VerticalTextBesideThePageIsReported(string width, bool reported) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:vertical-rl;height:60px;width:" + width + "'><p>One</p><p>Two</p><p>Three</p><p>Four</p><p>Five</p></div>"),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Equal(reported, rendered.Diagnostics.Any(diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.TextInkOutsideCanvas));
    }

    [Fact]
    public void HtmlRender_VerticalGeneratedBoxKeepsItsOwnSize() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>#a::before{content:'one two three';display:block;height:40px;min-width:200px;background:red}</style>"
            + "<div id='a' style='writing-mode:vertical-rl;height:200px'>after</div>"));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle box = Assert.Single(painted, item => item.Visual is HtmlRenderShape shape
            && shape.Shape.FillColor == OfficeColor.Red).Bounds;

        Assert.Equal(200D, box.Width, 1);
        Assert.Equal(40D, box.Height, 1);
        foreach (string word in new[] { "one", "two", "three" }) Assert.InRange(TextBounds(painted, word).Bottom, box.Top, box.Bottom + 0.5D);
        Assert.InRange(TextBounds(painted, "one").Right, box.Right - 40D, box.Right + 0.5D);
    }

    [Theory]
    [InlineData("<p><img style='writing-mode:vertical-rl;width:40px;height:20px' src='{0}'></p>")]
    [InlineData("<p style='writing-mode:vertical-rl'><img style='width:40px;height:20px' src='{0}'></p>")]
    [InlineData("<style>p::before{{content:url({0});display:block;writing-mode:vertical-rl}}</style><p>text</p>")]
    [InlineData("<style>p::before{{content:url({0})}}</style><p style='writing-mode:vertical-rl'>text</p>")]
    public void HtmlRender_ImagesStayUprightInEveryWritingMode(string html) {
        const string Image = "data:image/svg+xml;base64,PHN2ZyB4bWxucz0naHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmcnIHdpZHRoPSc0MCcgaGVpZ2h0PScyMCc+PHJlY3Qgd2lkdGg9JzQwJyBoZWlnaHQ9JzIwJyBmaWxsPSdyZWQnLz48L3N2Zz4=";
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(string.Format(html, Image)));
        OfficeRectangle image = Assert.Single(Paint(rendered), item => item.Visual is HtmlRenderImage or HtmlRenderDrawing).Bounds;

        Assert.Equal(40D, image.Width, 1);
        Assert.Equal(20D, image.Height, 1);
    }

    [Fact]
    public void HtmlRender_PositionedContentOfAnInterruptedVerticalLineIsPaintedOnce() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:vertical-rl;height:200px'><span style='position:relative'>before"
            + "<b style='position:absolute;top:0;left:0'>Note</b><div>block</div>after</span></div>"));

        Assert.Equal("Note", string.Concat(Paint(rendered).Where(item => item.Word == "Note").Select(item => (item.Visual as HtmlRenderText)?.Text)));
    }

    [Theory]
    [InlineData("vertical-rl")]
    [InlineData("vertical-lr")]
    public void HtmlRender_BackgroundOfAnInterruptedVerticalLineFollowsEachLine(string mode) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='font-size:20px;line-height:60px;writing-mode:" + mode + ";height:300px'><span style='background:red'>A long first line<br>Short<div>block</div></span></div>"));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle[] backgrounds = painted.Where(item => item.Visual is HtmlRenderShape shape
            && shape.Shape.FillColor == OfficeColor.Red).Select(item => item.Bounds).ToArray();

        Assert.Equal(2, backgrounds.Length);
        OfficeRectangle first = mode == "vertical-rl" ? backgrounds.OrderBy(box => box.Left).Last() : backgrounds.OrderBy(box => box.Left).First();
        OfficeRectangle second = backgrounds.Single(box => box != first);
        Assert.InRange(first.Height, second.Height * 2D, 300D);
    }

    [Theory]
    [InlineData("vertical-rl")]
    [InlineData("vertical-lr")]
    public void HtmlRender_BackgroundOfASmallSpanStaysBehindItsText(string mode) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='font-size:60px;writing-mode:" + mode + ";height:300px'>Tall<span style='font-size:10px;line-height:10px;vertical-align:super;background:red'>z<div>block</div></span></div>"));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle text = painted.Single(item => item.Visual is HtmlRenderText { Text: "z" }).Bounds;

        Assert.Contains(painted, item => item.Visual is HtmlRenderShape shape && shape.Shape.FillColor == OfficeColor.Red
            && item.Bounds.Left <= text.Left + 2D && item.Bounds.Right >= text.Right - 2D && item.Bounds.Width < 30D);
    }

    [Fact]
    public void HtmlRender_GeneratedVerticalCellsOfARowAreMeasuredSeparately() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>table{background:red}tr{writing-mode:vertical-rl;white-space:pre}"
            + "tr::before{content:'a'}tr::after{content:'b\\A c\\A d'}</style><table><tr><td>x</td></tr></table>"));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle Letter(string letter) => Assert.Single(painted, item => (item.Visual as HtmlRenderText)?.Text == letter).Bounds;

        // The lines of the last cell advance to the left, so a cell that is too narrow puts them over its neighbour.
        Assert.True(Letter("a").Right <= Letter("x").Left + 0.5D);
        Assert.True(Letter("x").Right <= Letter("d").Left + 0.5D);
        Assert.True(Letter("d").Right <= Letter("b").Left + 0.5D);
    }

    [Fact]
    public void HtmlRender_ManyLinesOfAnInterruptedVerticalSpanStayWithinTheOperationLimit() {
        string html = "<div style='writing-mode:vertical-rl;height:300px'><span style='background:red'>"
            + string.Concat(Enumerable.Repeat("x<br>", 1600)) + "<div>block</div></span></div>";

        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous });

        Assert.Equal(1600, Paint(rendered).Count(item => item.Visual is HtmlRenderShape shape && shape.Shape.FillColor == OfficeColor.Red));
    }

    [Theory]
    [InlineData("{0}")]
    [InlineData("<span style='opacity:0.5'>{0}</span>")]
    public void HtmlRender_TallUprightBoxStaysInItsLine(string wrapper) {
        string box = "<span style='display:inline-block;width:10px;height:100px;background:red'></span>";
        List<Painted> painted = Paint(HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:vertical-lr;height:300px'>a<br>" + string.Format(wrapper, box) + "<br>b<br>c</div>")));
        OfficeRectangle Letter(string letter) => painted.Single(item => (item.Visual as HtmlRenderText)?.Text == letter).Bounds;
        OfficeRectangle upright = Assert.Single(painted, item => item.Visual is HtmlRenderShape shape && shape.Shape.FillColor == OfficeColor.Red).Bounds;

        Assert.Equal(10D, upright.Width, 1);
        Assert.True(upright.Left >= Letter("a").Right - 0.5D);
        Assert.True(upright.Right <= Letter("b").Left + 0.5D);
    }

    [Theory]
    [InlineData("vertical-lr", "<span style='display:inline-block;width:100px;height:10px;background:red'></span>")]
    [InlineData("vertical-rl", "<span style='display:inline-block;width:100px;height:10px;background:red'></span>")]
    [InlineData("vertical-lr", "<span style='display:inline-block;min-width:100px;height:10px;background:red'></span>")]
    [InlineData("vertical-lr", "<span style='display:inline-block;box-sizing:border-box;width:100px;padding:2px;margin:0 3px;background:red'></span>")]
    [InlineData("vertical-lr", "<img width='100' height='10' src='data:image/svg+xml,%3Csvg xmlns=%22http://www.w3.org/2000/svg%22 width=%22100%22 height=%2210%22%3E%3Crect width=%22100%22 height=%2210%22 fill=%22red%22/%3E%3C/svg%3E'>")]
    public void HtmlRender_UprightBoxWiderThanTheLineLengthKeepsItsColumn(string mode, string box) {
        List<Painted> painted = Paint(HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:" + mode + ";height:20px'>a<br>" + box + "<br>b</div>")));
        OfficeRectangle Letter(string letter) => painted.Single(item => (item.Visual as HtmlRenderText)?.Text == letter).Bounds;

        // The letters stand on both sides of the box.
        double gap = mode == "vertical-lr" ? Letter("b").Left - Letter("a").Right : Letter("a").Left - Letter("b").Right;
        Assert.True(gap >= 99.5D);
    }

    [Theory]
    [InlineData("vertical-rl", "")]
    [InlineData("vertical-lr", "")]
    [InlineData("sideways-lr", "")]
    [InlineData("vertical-rl", "width:200px")]
    public void HtmlRender_VerticalCaptionIsPaintedInTheLinesItWasMeasuredWith(string mode, string table) {
        List<Painted> painted = Paint(HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<table style='" + table + "'><caption style='background:red;writing-mode:" + mode + "'>Unbreakable<br>second</caption><tr><td>x</td></tr></table>")));
        OfficeRectangle caption = Assert.Single(painted, item => item.Visual is HtmlRenderShape shape && shape.Shape.FillColor == OfficeColor.Red).Bounds;
        Painted[] letters = painted.Where(item => item.Visual is HtmlRenderText { Text: not "x" }).ToArray();

        Assert.True(caption.Height > 60D);
        Assert.All(letters, item => {
            Assert.InRange(item.Bounds.Left, caption.Left - 0.5D, caption.Right);
            Assert.InRange(item.Bounds.Right, caption.Left, caption.Right + 0.5D);
            Assert.InRange(item.Bounds.Bottom, caption.Top, caption.Bottom + 0.5D);
        });
        // The first line starts at the edge that the writing mode names.
        double edge = mode == "vertical-rl" ? caption.Right - letters.Max(item => item.Bounds.Right) : letters.Min(item => item.Bounds.Left) - caption.Left;
        Assert.InRange(edge, -0.5D, 3D);
    }

    [Theory]
    [InlineData("<div style='writing-mode:vertical-rl;white-space:nowrap'>{0}</div>")]
    [InlineData("<div style='writing-mode:vertical-rl'><p style='white-space:nowrap'>{0}</p></div>")]
    [InlineData("<table><tr><td style='writing-mode:vertical-rl;white-space:nowrap'>{0}</td></tr></table>")]
    public void HtmlRender_TextAfterVerticalLinesLongerThanTheSurfaceStartsBelowThem(string html) {
        string sentence = string.Join(" ", Enumerable.Repeat("word", 12)) + " end";
        List<Painted> painted = Paint(HtmlRenderEngine.Render(HtmlConversionDocument.Parse(string.Format(html, sentence) + "<p>after</p>"),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportHeight = 200D }));
        double bottom = painted.Where(item => item.Visual is HtmlRenderText { Text: not "after" }).Max(item => item.Bounds.Bottom);

        Assert.True(bottom > 300D);
        Assert.True(painted.Single(item => (item.Visual as HtmlRenderText)?.Text == "after").Bounds.Top >= bottom - 0.5D);
    }

    [Theory]
    [InlineData("0 auto")]
    [InlineData("0 0 0 auto")]
    public void HtmlRender_PositionedChildFollowsAVerticalBoxWithAutomaticMargins(string margin) {
        List<Painted> painted = Paint(HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='position:relative;width:400px'><div style='writing-mode:vertical-rl;height:100px;margin:" + margin + ";background:red'>"
            + "<span style='position:absolute;top:0;width:10px;height:10px;background:blue'></span>Text</div></div>")));
        OfficeRectangle Box(OfficeColor color) => painted.Single(item => item.Visual is HtmlRenderShape shape && shape.Shape.FillColor == color).Bounds;

        Assert.InRange(Box(OfficeColor.Blue).Left, Box(OfficeColor.Red).Left - 0.5D, Box(OfficeColor.Red).Right + 0.5D);
    }

    [Theory]
    [InlineData("<tr><td style='transform:rotate(180deg)'>{0}</td></tr>", 40, 1)]
    [InlineData("<tr style='transform:rotate(180deg)'><td>{0}</td></tr>", 40, 1)]
    [InlineData("<tbody style='transform:rotate(180deg)'><tr><td>{0}</td></tr></tbody>", 40, 1)]
    [InlineData("<tr><td style='transform:rotate(180deg)'>{0}</td></tr>", 12, 0)]
    [InlineData("<tr><td rowspan='2' style='transform:rotate(180deg)'>{0}</td><td>x</td></tr><tr><td>y</td></tr>", 12, 0)]
    [InlineData("<tbody style='transform:rotate(180deg)'><tr><td>{0}</td></tr><tr><td>x</td></tr><tr><td>y</td></tr></tbody>", 9, 0)]
    [InlineData("<thead><tr><th style='transform:rotate(180deg)'>{0}</th></tr></thead><tbody><tr><td>x</td></tr></tbody>", 9, 0)]
    public void HtmlRender_TransformedTableBoxesKeepTheirTextOnPages(string rows, int lines, int warnings) {
        string text = string.Join("<br>", Enumerable.Range(1, lines).Select(line => "line" + line));
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>@page{size:300px 300px;margin:0}body{margin:0;font:16px/20px sans-serif}td{padding:0}</style><p style='height:120px;margin:0'>before</p><table>"
            + string.Format(rows, text) + "</table>"), new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, HonorCssPageRules = true });
        string[] visible = Enumerable.Range(0, rendered.Pages.Count).SelectMany(page => Paint(rendered, page))
            .Where(item => item.Visual is HtmlRenderText && item.Bounds.Top >= -0.5D && item.Bounds.Bottom <= 300.5D)
            .Select(item => ((HtmlRenderText)item.Visual).Text).ToArray();

        for (int line = 1; line <= lines; line++) Assert.Single(visible, "line" + line);
        Assert.Equal(warnings, rendered.NativeDiagnostics.Count(item => item.Code == HtmlRenderDiagnosticCodes.TransformValueUnsupported));
    }

    [Fact]
    public void HtmlRender_VerticalInlineBlockWithColumnsKeepsAWidth() {
        OfficeRectangle box = Assert.Single(Paint(HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<span style='display:inline-block;writing-mode:vertical-rl;column-count:2;background:red'>one two three</span>"))),
            item => item.Visual is HtmlRenderShape shape && shape.Shape.FillColor == OfficeColor.Red).Bounds;

        Assert.True(box.Width > 20D);
    }

    [Fact]
    public void HtmlRender_LinesOfATranslucentSpanKeepTheirOrder() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='writing-mode:vertical-lr;height:300px'>x<br><span style='opacity:0.5'>first<br><b>second</b><br>third</span></div>"));
        List<Painted> painted = Paint(rendered);
        double[] lines = new[] { "x", "first", "second", "third" }
            .Select(word => painted.Single(item => (item.Visual as HtmlRenderText)?.Text == word).Bounds.Left).ToArray();

        Assert.Equal(lines.OrderBy(left => left), lines);
        for (int index = 1; index < lines.Length; index++) Assert.InRange(lines[index] - lines[index - 1], 10D, 30D);
    }

    [Theory]
    [InlineData("<table><tr><td style='writing-mode:vertical-rl'>{0}</td><td>after</td></tr></table>")]
    [InlineData("<div style='display:flex'><div style='writing-mode:vertical-rl'>{0}</div><p>after</p></div>")]
    [InlineData("<div style='display:grid;grid-template-columns:auto 1fr'><div style='writing-mode:vertical-rl'>{0}</div><p>after</p></div>")]
    [InlineData("<div style='float:left;writing-mode:vertical-rl'>{0}</div>")]
    public void HtmlRender_VerticalLinesDoNotDependOnTheWidthOfTheirBox(string html) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(string.Format(html, "one two three")),
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous });
        double[] lines = Paint(rendered).Where(item => item.Visual is HtmlRenderText { Text: not " " } && item.Word.StartsWith("one", StringComparison.Ordinal))
            .Select(item => Math.Round(item.Bounds.Left)).Distinct().ToArray();

        Assert.Single(lines);
    }

    [Theory]
    [InlineData("0 auto", 0.5D)]
    [InlineData("0 0 0 auto", 1D)]
    public void HtmlRender_AutomaticMarginsUseTheWidthOfTheLines(string margin, double share) {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<div style='width:400px;background:blue'><div style='writing-mode:vertical-rl;height:100px;margin:" + margin + ";background:red'>Text</div></div>"));
        List<Painted> painted = Paint(rendered);
        OfficeRectangle Box(OfficeColor color) => painted.Single(item => item.Visual is HtmlRenderShape shape && shape.Shape.FillColor == color).Bounds;
        OfficeRectangle outer = Box(OfficeColor.Blue), inner = Box(OfficeColor.Red);

        Assert.Equal(outer.Left + (400D - inner.Width) * share, inner.Left, 1);
    }

    [Fact]
    public void HtmlRender_VerticalBoxIsMeasuredForThePageItMovesTo() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>@page{size:600px 800px;margin:0}@page low{size:600px 200px;margin:0}body{margin:0}</style><p>first</p>"
            + "<div style='page:low'><div style='display:inline-block;writing-mode:vertical-rl;background:red'>"
            + string.Concat(Enumerable.Repeat("several words ", 12)) + "</div></div>"), new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });
        List<Painted> painted = Paint(rendered, 1);
        OfficeRectangle box = Assert.Single(painted, item => item.Visual is HtmlRenderShape shape && shape.Shape.FillColor == OfficeColor.Red).Bounds;

        Assert.Contains(painted, item => item.Visual is HtmlRenderText);
        Assert.All(painted.Where(item => item.Visual is HtmlRenderText), item => {
            Assert.InRange(item.Bounds.Left, box.Left - 0.5D, box.Right);
            Assert.InRange(item.Bounds.Bottom, box.Top, 200.5D);
        });
    }

    [Theory]
    [InlineData("<div style='display:inline-block;writing-mode:vertical-rl'>", "</div>")]
    [InlineData("<table><tr><td style='writing-mode:vertical-rl'><div style='display:inline-block;writing-mode:vertical-rl'>", "</div></td></tr></table>")]
    [InlineData("<table><caption style='writing-mode:vertical-rl'>", "</caption><tr><td>x</td></tr></table>")]
    public void HtmlRender_NestedVerticalBoxesAreNotMeasuredAgainPerLevel(string open, string close) {
        const int Levels = 14;
        string html = string.Concat(Enumerable.Repeat(open, Levels)) + "Text" + string.Concat(Enumerable.Repeat(close, Levels));
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html),
            new HtmlRenderOptions { MaxLayoutOperations = 40000 });

        TextBounds(Paint(rendered), "Text");
    }

    [Fact]
    public void HtmlRender_VerticalTextBesideThePageIsReportedOnceWhenPagesAreLaidOutAgain() {
        HtmlRenderDocument rendered = HtmlRenderEngine.Render(HtmlConversionDocument.Parse(
            "<style>a::after{content:target-counter(attr(href),page)}</style><a href='#end'>see </a>"
            + "<div style='writing-mode:vertical-rl;height:60px;width:20px'><p>One</p><p>Two</p><p>Three</p><p>Four</p></div>"
            + "<h2 id='end' style='break-before:page'>End</h2>"), new HtmlRenderOptions { Mode = HtmlRenderMode.Paged });

        Assert.Single(rendered.Diagnostics, diagnostic => diagnostic.Code == HtmlRenderDiagnosticCodes.TextInkOutsideCanvas);
    }

    private static OfficeRectangle TextBounds(IEnumerable<Painted> painted, string word) {
        OfficeRectangle[] parts = painted.Where(item => item.Visual is HtmlRenderText text
            && item.Word.Contains(word) && word.Contains(text.Text)).Select(item => item.Bounds).ToArray();
        Assert.NotEmpty(parts);
        return new OfficeRectangle(parts.Min(part => part.Left), parts.Min(part => part.Top),
            parts.Max(part => part.Right), parts.Max(part => part.Bottom));
    }

    private static List<Painted> Paint(HtmlRenderDocument document, int page = 0) {
        var result = new List<Painted>();
        Visit(document.Pages[page].Scene, OfficeTransform.Identity, string.Empty);
        return result;

        void Visit(IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform, string word) {
            foreach (HtmlRenderVisual visual in visuals) {
                switch (visual) {
                    case HtmlRenderEffectGroup effect: Visit(effect.Visuals, effect.Transform.Then(transform), word); break;
                    case HtmlRenderLogicalTextGroup logical: Visit(logical.Visuals, transform, logical.Text); break;
                    case HtmlRenderSemanticGroup semantic: Visit(semantic.Visuals, transform, word); break;
                    case HtmlRenderLayoutRegion region: Visit(region.Visuals, transform, word); break;
                    case HtmlRenderClipGroup clip: Visit(clip.Visuals, transform, word); break;
                    default:
                        OfficePoint[] corners = {
                            transform.TransformPoint(new OfficePoint(visual.X, visual.Y)),
                            transform.TransformPoint(new OfficePoint(visual.X + visual.Width, visual.Y)),
                            transform.TransformPoint(new OfficePoint(visual.X, visual.Y + visual.Height)),
                            transform.TransformPoint(new OfficePoint(visual.X + visual.Width, visual.Y + visual.Height))
                        };
                        result.Add(new Painted(visual, word.Length > 0 ? word : (visual as HtmlRenderText)?.Text ?? string.Empty,
                            new OfficeRectangle(corners.Min(point => point.X), corners.Min(point => point.Y),
                                corners.Max(point => point.X), corners.Max(point => point.Y))));
                        break;
                }
            }
        }
    }

    private sealed record Painted(HtmlRenderVisual Visual, string Word, OfficeRectangle Bounds);
    private readonly record struct OfficeRectangle(double Left, double Top, double Right, double Bottom) {
        internal double Width => Right - Left;
        internal double Height => Bottom - Top;
    }
}
