using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public class HtmlToWordLostText {
    [Fact]
    public void MenusAndTextOutsideListItemsKeepTheirPlaceInTheList() {
        using WordDocument document = HtmlConversionDocument.Parse(
            "<menu>before<li>first</li>between<li>second</li></menu><p>after</p>").ToWord();

        Assert.Equal(new[] { "before", "first", "between", "second", "after" },
            document.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length > 0));
        Assert.Equal(new[] { "first", "second" }, document.Paragraphs.Where(paragraph => paragraph.IsListItem && paragraph.Text.Length > 0).Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void ATableBetweenListItemsStaysBetweenThem() {
        using WordDocument document = HtmlConversionDocument.Parse(
            "<ul><li>first</li><table><tr><td>middle</td></tr></table><li>second</li><li>third</li></ul>").ToWord();

        string html = document.ToHtml();
        int[] positions = new[] { "first", "middle", "second", "third" }.Select(word => html.IndexOf(word, StringComparison.Ordinal)).ToArray();
        Assert.DoesNotContain(-1, positions);
        Assert.Equal(positions.OrderBy(position => position), positions);
    }

    [Fact]
    public void ContentABrowserHidesBecomesHiddenWordTextThatHtmlExportLeavesOut() {
        using WordDocument document = HtmlConversionDocument.Parse(
            "<p>shown <span style=\"display:none\">secret-run</span>text</p>" +
            "<div hidden><p>secret-block</p><ul><li>secret-item</li></ul></div>" +
            "<dialog>secret-dialog</dialog><dialog open>open-dialog</dialog>" +
            "<table><tr><td>cell</td></tr><tr style=\"display:none\"><td>secret-row</td></tr></table>" +
            "<div style=\"visibility:hidden\">secret-parent <b style=\"visibility:visible\">visible-child</b></div>").ToWord();

        string[] secrets = { "secret-run", "secret-block", "secret-item", "secret-dialog", "secret-row", "secret-parent" };
        List<WordParagraph> runs = document.Paragraphs.Concat(document.Tables.SelectMany(table => table.Rows)
            .SelectMany(row => row.Cells).SelectMany(cell => cell.Paragraphs)).ToList();
        foreach (string secret in secrets) Assert.True(Assert.Single(runs, run => run.Text.Contains(secret)).Hidden, secret);

        string html = document.ToHtml();
        Assert.DoesNotContain("secret", html);
        foreach (string shown in new[] { "shown", "text", "open-dialog", "cell", "visible-child" }) Assert.Contains(shown, html);
    }

    [Fact]
    public void AHiddenChoiceDoesNotHideTheOtherChoicesOfItsGroup() {
        using WordDocument document = HtmlConversionDocument.Parse(
            "<p><input type=\"radio\" name=\"size\" value=\"Unset\" style=\"display:none\"><input type=\"radio\" name=\"size\" value=\"Large\" checked></p>").ToWord();

        Assert.Contains("Large", document.ToHtml());
        Assert.DoesNotContain("Unset", document.ToHtml());
    }

    [Fact]
    public void InlineDrawingsKeepTheirWords() {
        using WordDocument document = HtmlConversionDocument.Parse(
            "<svg width=\"40\" height=\"20\"><text x=\"1\" y=\"10\">Chart label</text><text style=\"display:none\">secret</text><foreignObject><p>one</p><p>two</p><svg><text>three</text></svg></foreignObject></svg>").ToWord();

        Assert.Equal("Chart label one two three", Assert.Single(document.Images).AltText);
    }
}
