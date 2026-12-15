using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

// Word draws a blank paragraph as one line; an empty HTML block has no height.
public class HtmlWordToHtmlBlankParagraphs {
    [Fact]
    public void BlankParagraphKeepsOneLine() {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        document.AddParagraph();
        document.AddParagraph("After");

        var paragraphs = new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p");

        Assert.Equal(new[] { "Before", "<br>", "After" }, paragraphs.Select(_ => _.InnerHtml));
    }

    [Fact]
    public void BlankParagraphTakesTheSizeOfItsParagraphMark() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Alignment = WordParagraphAlignment.Center;
        var paragraphProperties = paragraph.Node().WChild("pPr");
        var markProperties = paragraphProperties.Append(paragraphProperties.CreateElement(WordXml.W, "rPr"));
        var size = markProperties.Append(markProperties.CreateElement(WordXml.W, "sz"));
        size.SetAttribute(WordXml.W, "val", "56");

        var blank = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        Assert.Equal("<br>", blank.InnerHtml);
        Assert.Equal("text-align:center;font-size:28pt", blank.GetAttribute("style"));
    }

    [Fact]
    public void BlankParagraphComesBackAsOneBlankParagraph() {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        document.AddParagraph();
        document.AddParagraph("After");

        using var imported = OfficeIMO.Html.HtmlConversionDocument.Parse(document.ToHtml()).ToWord();

        Assert.Equal(new[] { "Before", "", "After" }, imported.Paragraphs.Select(_ => _.Text));
        Assert.All(imported.Paragraphs, _ => Assert.Null(_.Break));
    }

    [Fact]
    public void BlankParagraphKeepsItsMarkSizeThroughARoundTrip() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        var paragraphProperties = paragraph.Node().WChild("pPr");
        var markProperties = paragraphProperties.Append(paragraphProperties.CreateElement(WordXml.W, "rPr"));
        var size = markProperties.Append(markProperties.CreateElement(WordXml.W, "sz"));
        size.SetAttribute(WordXml.W, "val", "56");

        using var imported = OfficeIMO.Html.HtmlConversionDocument.Parse(document.ToHtml()).ToWord();
        var blank = Assert.Single(new HtmlParser().ParseDocument(imported.ToHtml()).QuerySelectorAll("p"));

        Assert.Equal("<br>", blank.InnerHtml);
        Assert.Contains("font-size:28pt", blank.GetAttribute("style"));
    }

    [Fact]
    public void BlankParagraphWithBookmarksKeepsOneLine() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.AddBookmark("First");
        paragraph.AddBookmark("Second");

        var blank = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        Assert.Equal("br", blank.Children.Last().LocalName);
    }

    [Theory]
    [InlineData("<p>One</p><p><br></p><p>Two</p>", 0)]
    [InlineData("<div> <br> </div>", 0)]
    [InlineData("<blockquote><br></blockquote>", 0)]
    [InlineData("<p>One<br>Two</p>", 1)]
    [InlineData("<blockquote>One<div><br></div>Two</blockquote>", 1)]
    public void LineBreakAloneInABlockIsTheBlankLineItself(string html, int breaks) {
        using var imported = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();

        Assert.Equal(breaks, imported.Paragraphs.Count(_ => _.Break != null));
    }

    [Fact]
    public void BlankParagraphWithAHiddenMarkStaysEmpty() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Alignment = WordParagraphAlignment.Center;
        var paragraphProperties = paragraph.Node().WChild("pPr");
        var markProperties = paragraphProperties.Append(paragraphProperties.CreateElement(WordXml.W, "rPr"));
        markProperties.Append(markProperties.CreateElement(WordXml.W, "vanish"));

        var blank = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        Assert.Equal(string.Empty, blank.InnerHtml);
    }
}
