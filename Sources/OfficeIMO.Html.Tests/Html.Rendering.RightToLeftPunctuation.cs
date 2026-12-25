using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // The expected text is what a browser shows from left to right.
    [Theory]
    [InlineData("<p dir='rtl'>Latin text.</p>", ".Latin text")]
    [InlineData("<div style='direction:rtl'><p>Latin <b>text</b>?</p></div>", "?Latin text")]
    [InlineData("<p dir='rtl'>Latin (text)!</p>", "!Latin (text)")]
    [InlineData("<p dir='rtl'>Total 1,234.50.</p>", ".Total 1,234.50")]
    [InlineData("<p dir='rtl'>שלום Latin.</p>", ".Latin םולש")]
    [InlineData("<p dir='rtl'>First.<br>Second.</p>", ".First.Second")]
    [InlineData("<p dir='rtl'><span dir='ltr'>Latin text.</span></p>", "Latin text.")]
    [InlineData("<p dir='rtl'>First.<br><span dir='ltr'>A.</span> Second.</p>", ".First.Second A.")]
    [InlineData("<p dir='rtl'><span dir='ltr' style='display:contents'>Latin text.</span></p>", "Latin text.")]
    [InlineData("<style>@layer x{span{unicode-bidi:normal}}</style><p dir='rtl'><span dir='ltr'>Latin text.</span></p>", ".Latin text")]
    [InlineData("<p dir='auto'>Latin text.</p>", "Latin text.")]
    [InlineData("<p dir='rtl'><span dir='ltr'>A&#x202c;<br>B.</span></p>", "AB.")]
    [InlineData("<p dir='rtl'><span dir='ltr'>&#x202a;A.</span><br>B.</p>", "A..B")]
    public void HtmlText_PunctuationFollowsARightToLeftParagraph(string html, string expected) {
        HtmlRenderDocument document = HtmlRenderTestDriver.Render("<style>p{margin:0;font:16px Arial}</style>" + html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 400D,
            ViewportHeight = 60D,
            Margins = HtmlRenderMargins.All(0D)
        });

        string painted = string.Concat(EnumerateRenderVisuals(document.Pages[0].Visuals).OfType<HtmlRenderText>()
            .OrderBy(static text => text.Y).ThenBy(static text => text.X).Select(static text => text.Text));

        Assert.Equal(expected, painted.Trim());
    }

    [Fact]
    public void HtmlText_RightToLeftParagraphKeepsHiddenTextOutAndLeadersIn() {
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 400D, Margins = HtmlRenderMargins.All(0D) };
        HtmlRenderDocument hidden = HtmlRenderTestDriver.Render(
            "<p dir='rtl'>Visible.<span style='visibility:hidden'>Hidden</span></p>", options);
        HtmlRenderDocument leader = HtmlRenderTestDriver.Render(
            "<style>a::after{content:leader('.') '7'}</style><p dir='rtl'><a>Chapter 1.</a></p>", options);

        Assert.DoesNotContain("Hidden", hidden.Text);
        Assert.Contains("Visible.", hidden.Text);
        Assert.Contains(EnumerateRenderVisuals(leader.Pages[0].Visuals), static visual => visual.Source.Contains("::after")
            && visual.Width > 200D);
    }

    [Fact]
    public void HtmlText_RightToLeftParagraphKeepsTheRunningHeaderInsideIt() {
        HtmlRenderDocument rendered = RenderMarginSizing(300D, "@top-center{content:element(chapter);width:80px}",
            body: "<p dir='rtl'>Before <span style='position:running(chapter)'>HEADER</span> after.</p>");

        Assert.Contains(EnumerateRenderVisuals(Assert.Single(rendered.Pages).Scene).OfType<HtmlRenderText>(), static text => text.Text == "HEADER");
    }

    // A PDF draws reordered lines as outlines with one hidden text layer, which selects less precisely than plain words.
    [Theory]
    [InlineData("<p>one <span dir='ltr'>two</span> three</p>", true)]
    [InlineData("<p style='direction:rtl'>שלום <span dir='ltr'>two</span></p>", false)]
    public void HtmlText_OnlyADirectionThatDiffersFromTheParagraphReordersTheLine(string html, bool plain) {
        HtmlRenderDocument document = HtmlRenderTestDriver.Render(html,
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 400D });

        Assert.Equal(plain, EnumerateRenderVisuals(document.Pages[0].Visuals).OfType<HtmlRenderText>().All(static text => !text.BidiVisualOrderResolved));
    }

    // Marking the direction of left-to-right text inside a left-to-right paragraph must not show.
    [Theory]
    [InlineData("A <span> B</span> C")]
    [InlineData("A <span>B </span> C")]
    [InlineData("<span> A B</span> C")]
    [InlineData("A <span>B </span>")]
    [InlineData("A <span> </span> B")]
    [InlineData("alpha beta <span> gamma delta </span> epsilon zeta")]
    [InlineData("alpha beta gamma<span>delta</span> epsilon")]
    [InlineData("alpha beta gam <span style='padding:0 12px;border:1px solid red'> delta </span> epsilon")]
    [InlineData("alpha <span style='white-space:nowrap'> beta gamma </span> delta")]
    [InlineData("<span>alpha<br></span>beta <span>gamma<br></span>")]
    [InlineData("<i style='float:left;width:30px;height:10px'></i>alpha <span> beta gamma </span> delta epsilon")]
    [InlineData("<i style='float:left;width:30px;height:10px'></i><span>alpha<br></span>")]
    [InlineData("<b style='display:inline-block;width:20px;height:9px'></b> <span> alpha </span> beta")]
    [InlineData("<style>p{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}</style>alpha beta <span>gamma delta</span>")]
    [InlineData("<style>p::first-line{color:red}p::first-letter{color:blue}</style><span>alpha beta</span> <span> gamma delta</span>")]
    [InlineData("a<span style='font-size:60px;line-height:80px'></span><b style='display:inline-block;width:9px;height:9px'></b>")]
    [InlineData("<style>p{white-space:pre}</style><span style='padding:0 10px'>alpha\n</span>")]
    [InlineData("<style>p{line-clamp:1;overflow:hidden}</style><span><i style='float:left;width:20px;height:10px'></i>alpha</span>")]
    [InlineData("<style>p{text-align:justify}</style>alpha <span> beta </span> gamma delta <span>epsilon </span> zeta")]
    public void HtmlText_DirectionMarksDoNotChangeSpacesOrLineBreaks(string content) {
        IReadOnlyList<string> plain = PaintedText(content);

        Assert.Equal(plain, PaintedText(content.Replace("<span", "<span dir='ltr'")));
        Assert.Equal(plain, PaintedText(content.Replace("<span", "<span dir='auto'")));
        Assert.Equal(plain, PaintedText(content.Replace("<span", "<bdi").Replace("</span>", "</bdi>")));

        static IReadOnlyList<string> PaintedText(string content) {
            HtmlRenderDocument document = HtmlRenderTestDriver.Render(
                "<style>body{margin:0}p{margin:0;width:120px;font:16px Arial}</style><p>" + content + "</p><p>after</p>", new HtmlRenderOptions {
                    Mode = HtmlRenderMode.Continuous,
                    ViewportWidth = 300D,
                    ViewportHeight = 60D,
                    Margins = HtmlRenderMargins.All(0D)
                });
            // Spaces are compared through the position of the words around them.
            return EnumerateRenderVisuals(document.Pages[0].Visuals).OfType<HtmlRenderText>()
                .SelectMany(static text => Words(text)).OrderBy(static word => word.Y).ThenBy(static word => word.X)
                .Select(static word => FormattableString.Invariant($"{word.Text} {word.X:0.0} {word.Y:0.0}")).ToArray();
        }

        static IEnumerable<(string Text, double X, double Y)> Words(HtmlRenderText text) {
            string trimmed = text.Text.TrimStart(' ');
            double lead = trimmed.Length == text.Text.Length ? 0D : text.Width * (text.Text.Length - trimmed.Length) / Math.Max(1, text.Text.Length);
            if (trimmed.Trim().Length > 0) yield return (trimmed.Trim(), Math.Round(text.X + lead), Math.Round(text.Y));
        }
    }
}
