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
    [InlineData("<p dir='auto'>Latin text.</p>", "Latin text.")]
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
}
