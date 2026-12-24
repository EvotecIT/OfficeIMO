using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    /// <summary>Positions come from the CSS float rules, for a page 400 pixels wide.</summary>
    [Theory]
    // A float never starts above an earlier one, even when the space there is free.
    [InlineData("<div id='a' style='float:left;width:200px;height:40px'></div><div id='b' style='float:left;width:250px;height:20px'></div>"
        + "<div id='c' style='float:right;width:50px;height:10px'></div>", "a:0,0 b:0,40 c:350,40")]
    // A right float wider than its box sticks out on the left, and a left one on the right.
    [InlineData("<div style='margin-left:200px'><div id='a' style='float:right;width:300px;height:10px'></div>"
        + "<div id='b' style='float:left;width:300px;height:10px'></div></div>", "a:100,0 b:200,10")]
    // Old column layouts pull the side column over the free margin of a full-width main column.
    [InlineData("<div id='main' style='float:left;width:100%;height:50px'></div><div id='left' style='float:left;width:80px;height:30px;margin-left:-100%'></div>"
        + "<div id='right' style='float:left;width:60px;height:30px;margin-left:-60px'></div>", "main:0,0 left:0,0 right:340,0")]
    // The usual ways to end a row of floats.
    [InlineData("<style>.row::after{content:'';display:table;clear:both}</style><div class='row'><div id='a' style='float:left;width:90px;height:40px'></div></div>"
        + "<div id='next' style='height:10px'></div>", "a:0,0 next:0,40")]
    [InlineData("<div><div id='a' style='float:left;width:90px;height:40px'></div>text<br clear='all'></div><div id='next' style='height:10px'></div>", "a:0,0 next:0,40")]
    [InlineData("<div>text<span id='a' style='float:left;width:400px;height:40px'></span><br clear='all'></div><div id='next' style='height:10px'></div>", "a:0,10 next:0,50")]
    // The clearing box keeps its own margin when that already reaches below the float.
    [InlineData("<style>.row::after{content:'';display:block;clear:both;margin-top:100px;height:10px}</style><div class='row'><div id='a' style='float:left;width:90px;height:40px'></div></div>"
        + "<div id='next' style='height:10px'></div>", "a:0,0 next:0,110")]
    [InlineData("<style>.row::after{content:'';display:block;clear:both;margin-top:15px;height:10px}</style><div class='row'><div id='a' style='float:left;width:90px;height:40px'></div></div>"
        + "<div id='next' style='height:10px'></div>", "a:0,0 next:0,50")]
    // Without a float there is nothing to clear, and the negative margin stays.
    [InlineData("<style>.row::after{content:'';display:block;clear:both;margin-top:-10px;height:20px}</style><div class='row'><div style='height:30px'></div></div>"
        + "<div id='next' style='height:10px'></div>", "next:0,40")]
    // The next float stands beside the full painted width.
    [InlineData("<div style='width:100px'><div id='a' style='float:left;min-width:150px;height:10px'>x</div></div><div id='b' style='float:left;width:90px;height:10px'></div>",
        "a:0,0 b:150,0")]
    [InlineData("<div id='a' style='float:left;box-sizing:border-box;width:0;height:20px;border:10px solid'></div><div id='b' style='float:left;width:90px;height:10px'></div>",
        "a:0,0 b:20,0")]
    // A nested float that moves up with its box still waits for the end of the float beside it.
    [InlineData("<p style='margin:0 0 50px'>text</p><div style='float:left;width:300px;height:40px'></div>"
        + "<div><div id='b' style='float:left;width:300px;height:10px'></div><p style='margin:50px 0'>text</p></div>", "b:0,100")]
    // A margin that collapses with the one above moves the box up, but not its float above an earlier one.
    [InlineData("<p style='margin:0 0 20px'>text</p><div style='float:left;width:400px;height:40px'></div><div id='a' style='float:left;width:90px;height:10px'></div>"
        + "<div><div id='b' style='float:left;width:90px;height:10px'></div><p style='margin:20px 0'>text</p></div>", "a:0,70 b:90,70")]
    // The margin of the first paragraph leaves its box, and the picture before it moves along.
    [InlineData("<div id='box'><div id='a' style='float:left;width:90px;height:10px'></div><p style='margin:20px 0'>text</p></div>", "a:0,20 box:0,20")]
    // The margins of the box and its paragraph collapse into one, so the next float finds the first one where it is painted.
    [InlineData("<div style='margin-top:25px'><div id='a' style='float:left;width:90px;height:33px'></div><p style='margin:20px 0'>text</p></div>"
        + "<div id='b' style='float:left;width:90px;height:10px'></div>", "a:0,25 b:90,55")]
    [InlineData("<div style='margin-top:25px'><div id='a' style='float:left;width:90px;height:25px'></div><p style='margin:20px 0'>text</p></div>"
        + "<div id='b' style='float:left;width:90px;height:10px'></div>", "a:0,25 b:0,55")]
    // A cleared section stands right below the float, without adding the margin of its paragraph again.
    [InlineData("<style>section{clear:both}p{margin:20px 0}</style><section><div id='a' style='float:left;width:90px;height:40px'></div><p>text</p></section>"
        + "<section id='box'><div id='b' style='float:left;width:90px;height:40px'></div><p>text</p></section>", "a:0,20 box:0,60 b:0,60")]
    // Markup from before CSS floats.
    [InlineData("<img id='a' hspace='20' vspace='15' style='float:left;width:40px;height:40px;margin:auto' src='data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7'>", "a:0,0")]
    [InlineData("<table id='a' align='right' width='100' cellspacing='0' cellpadding='0'><tr><td>x</td></tr></table>text", "a:300,0")]
    public void HtmlFloat_StandsWhereBrowsersPlaceIt(string html, string expected) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0;font:10px/10px Arial}[id]{background:#eee}</style>" + html, 400D);

        foreach (string item in expected.Split(' ')) {
            string[] parts = item.Split(':', ',');
            HtmlRenderShape shape = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>(),
                candidate => candidate.Source.EndsWith("#" + parts[0], StringComparison.Ordinal) && candidate.Shape.FillColor.HasValue);
            Assert.Equal(item, parts[0] + ":" + Math.Round(shape.X) + "," + Math.Round(shape.Y));
        }
    }

    /// <summary>Each level can move its float once it knows the paragraph's margin; repeating the levels below every time would reach the operation limit.</summary>
    [Theory]
    [InlineData("<div>{f}{0}</div>")]
    [InlineData("<div style='margin-top:7px'>{f}{0}<p>b</p></div>")]
    [InlineData("<p>a</p>{f}<div>{f}{0}</div>")]
    public void HtmlFloat_DeeplyNestedLeadingFloatsStayWithinTheOperationLimit(string level) {
        string html = "<p>text</p>";
        for (int depth = 0; depth < 20; depth++) html = level.Replace("{0}", html).Replace("{f}", "<i style='float:left;width:5px;height:5px'></i>");

        HtmlRenderDocument rendered = RenderFloatPages("<div style='float:left;width:5px;height:300px'></div>" + html, 600D, 800D);

        Assert.Contains("text", rendered.Text);
    }

    [Theory]
    [InlineData("", "float:left")]
    [InlineData("position:relative", "position:absolute")]
    [InlineData("display:flex", "")]
    [InlineData("display:grid", "")]
    [InlineData("", "display:inline-block")]
    public void IndependentBox_KeepsTheMarginsOfItsContentInside(string parent, string style) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0;font:10px/10px Arial}p{margin:20px 0}</style><div style='" + parent
            + "'><div id='card' style='background:#eee;width:100px;" + style + "'><p>text</p></div></div>", 400D);

        HtmlRenderShape card = FindFlexShape(rendered, "div#card");
        Assert.Equal(0D, card.Y, 2);
        Assert.Equal(50D, card.Height, 2);
    }

    [Theory]
    [InlineData("<div>{0}</div>")]
    [InlineData("<div><div style='height:100px'>Intro</div><div>{0}</div></div>", 0D)]
    public void HtmlFloat_GalleryFillsThePageBeforeItContinues(string wrapper, double introHeight = 100D) {
        string items = string.Concat(Enumerable.Range(1, 6).Select(index =>
            "<div id='item" + index + "' style='float:left;width:100px;height:100px;background:#eee'><div style='height:60px'>x</div></div>"));
        HtmlRenderDocument rendered = RenderFloatPages("<div style='height:" + introHeight + "px'></div>" + wrapper.Replace("{0}", items), 300D, 250D);

        string[] pages = rendered.Pages.Select(page => string.Join(" ", EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderShape>()
            .Where(shape => shape.Source.StartsWith("div#item", StringComparison.Ordinal))
            .Select(shape => shape.Source.Substring(8) + ":" + Math.Round(shape.Y)))).ToArray();
        Assert.Equal(new[] { "1:100 2:100 3:100", "4:0 5:0 6:0" }, pages);
    }

    [Fact]
    public void HtmlFloat_LongColumnStartsOnTheRemainingPage() {
        string column = string.Concat(Enumerable.Range(1, 9).Select(index => "<p style='margin:0 0 10px'>line" + index + "</p>"));
        HtmlRenderDocument rendered = RenderFloatPages("<div style='height:40px'>Header</div><div style='float:left;width:200px'>" + column + "</div>", 300D, 200D);

        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), text => text.Text.Contains("line1", StringComparison.Ordinal));
        Assert.Contains(EnumerateRenderVisuals(rendered.Pages[1].Scene).OfType<HtmlRenderText>(), text => text.Text.Contains("line9", StringComparison.Ordinal));
    }

    private static HtmlRenderDocument RenderFloatPages(string html, double width, double height) =>
        HtmlRenderTestDriver.Render("<!DOCTYPE html><style>body{margin:0;font:10px/10px Arial}</style><body>" + html + "</body>", new HtmlRenderOptions {
            Mode = HtmlRenderMode.Paged,
            PageSize = new OfficePageSize(global::OfficeIMO.OfficeLength.Inches(width / HtmlRenderOptions.CssPixelsPerInch),
                global::OfficeIMO.OfficeLength.Inches(height / HtmlRenderOptions.CssPixelsPerInch)),
            HonorCssPageRules = false,
            Margins = HtmlRenderMargins.All(0D)
        });
}
