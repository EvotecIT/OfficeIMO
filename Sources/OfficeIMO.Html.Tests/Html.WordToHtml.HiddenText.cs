using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

// Hidden Word text (w:vanish) was written as ordinary visible text.
public class HtmlWordToHtmlHiddenText {
    [Fact]
    public void HiddenRunIsLeftOutAndReported() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Visible text.");
        paragraph.AddText(" Drafting note.").Hidden = true;

        var result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions());

        var html = new HtmlParser().ParseDocument(result.RequireValue());
        Assert.Equal("Visible text.", Assert.Single(html.QuerySelectorAll("p")).TextContent);
        Assert.Single(result.Report.Diagnostics, _ => _.Code == "word-hidden-text-omitted");
    }

    [Fact]
    public void ParagraphWithAHiddenMarkAndOnlyHiddenTextIsLeftOut() {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        WordParagraph hidden = document.AddParagraph("Answer key");
        hidden.Hidden = true;
        var paragraphProperties = hidden.Node().WChild("pPr");
        if (paragraphProperties.IsNone) {
            paragraphProperties = hidden.Node().InsertBefore(hidden.Node().CreateElement(WordXml.W, "pPr"), hidden.Node().FirstChild);
        }
        var markProperties = paragraphProperties.Append(paragraphProperties.CreateElement(WordXml.W, "rPr"));
        markProperties.Append(markProperties.CreateElement(WordXml.W, "vanish"));
        document.AddParagraph("After");

        var paragraphs = new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p");

        Assert.Equal(new[] { "Before", "After" }, paragraphs.Select(_ => _.TextContent));
    }

    [Fact]
    public void ParagraphWhoseMarkShowsKeepsItsLine() {
        using var document = WordDocument.Create();
        document.AddParagraph("Answer key").Hidden = true;

        var paragraph = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        Assert.Equal("<br>", paragraph.InnerHtml);
    }

    [Fact]
    public void TextHiddenByItsStyleIsLeftOutUnlessTheRunShowsIt() {
        using var document = WordDocument.Create();
        var styles = WordRunFormatting.GetStylesRoot(document);
        var style = styles.Append(styles.CreateElement(WordXml.W, "style"));
        style.SetAttribute(WordXml.W, "type", "character");
        style.SetAttribute(WordXml.W, "styleId", "Secret");
        var styleRunProperties = style.Append(style.CreateElement(WordXml.W, "rPr"));
        styleRunProperties.Append(styleRunProperties.CreateElement(WordXml.W, "vanish"));
        WordParagraph paragraph = document.AddParagraph("Shown.");
        paragraph.AddText(" Styled secret.").CharacterStyleId = "Secret";
        WordParagraph shown = paragraph.AddText(" Styled but shown.");
        shown.CharacterStyleId = "Secret";
        shown.Hidden = false;

        var html = new HtmlParser().ParseDocument(document.ToHtml());

        Assert.Equal("Shown. Styled but shown.", Assert.Single(html.QuerySelectorAll("p")).TextContent);
    }
}
