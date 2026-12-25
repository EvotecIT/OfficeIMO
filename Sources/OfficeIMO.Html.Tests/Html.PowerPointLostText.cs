using OfficeIMO.Html;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using Xunit;

namespace OfficeIMO.Tests;

public class HtmlPowerPointLostText {
    [Fact]
    public void SlidesShowTheWordsABrowserShows() {
        string text = ToSlideText("<style>.n::before{content:'Note: '}.n::after{content:'secret';visibility:hidden}.swap{visibility:hidden}.swap::before{content:'Swapped';visibility:visible}ul::before{content:'Introduction'}</style><nav><a href=\"#x\">Menu link</a></nav>" +
            "<p class=\"n\">Body</p><p>Name <input value=\"Ada\"></p><ul><span>one</span> <span>two</span>Loose<li>Item</li><li hidden>secret</li>Between<li>Last</li></ul>" +
            "<p style=\"display:none\">secret</p><dialog>secret</dialog><p class=\"swap\">secret</p><noscript>No script</noscript>");

        foreach (string shown in new[] { "Menu link", "Note: Body", "Ada", "Introduction", "Swapped", "one two", "Loose", "Item", "Between", "No script" }) Assert.Contains(shown, text);
        Assert.DoesNotContain("secret", text);
    }

    [Fact]
    public void ListItemsAndTableCellsWithSeveralLinesKeepEachLineOnce() {
        string text = ToSlideText("<ul><li>First line<br>Second line</li></ul>" +
            "<table><tr><td>Cell one<p>Cell two</p></td></tr></table>");

        foreach (string line in new[] { "First line", "Second line", "Cell one", "Cell two" }) {
            Assert.Single(text.Split('\n'), item => item == line);
        }
    }

    private static string ToSlideText(string body) {
        using PowerPointDocument deck = HtmlConversionDocument.Parse("<html><body><h1>Title</h1>" + body + "</body></html>")
            .ToPowerPoint(new HtmlPowerPointExportOptions { Mode = HtmlImportMode.Auto });
        IEnumerable<string> boxes = deck.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text);
        IEnumerable<string> cells = deck.Slides.SelectMany(slide => slide.Tables).SelectMany(table => table.Rows)
            .SelectMany(row => row.Cells).Select(cell => cell.Text);
        return string.Join("\n", boxes.Concat(cells)).Replace("\r\n", "\n").Replace('\v', '\n');
    }
}
