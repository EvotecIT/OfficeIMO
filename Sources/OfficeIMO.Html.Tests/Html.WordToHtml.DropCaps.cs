using AngleSharp.Html.Parser;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

// Word keeps a drop cap in a framed paragraph of its own, which was written as a line above the text.
public class HtmlWordToHtmlDropCaps {
    [Fact]
    public void DropCapFloatsAtTheStartOfTheNextParagraph() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "O");
        document.AddParagraph("nce upon a time the text wrapped beside a large initial.");

        var paragraph = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        var dropCap = Assert.IsAssignableFrom<AngleSharp.Dom.IElement>(paragraph.FirstElementChild);
        Assert.Equal("word-drop-cap", dropCap.GetAttribute("class"));
        Assert.Equal("float:left;line-height:53pt;margin-right:6pt", dropCap.GetAttribute("style"));
        Assert.Equal("Once upon a time the text wrapped beside a large initial.", paragraph.TextContent);
    }

    [Fact]
    public void MarginDropCapHangsBeforeTheText() {
        using var document = WordDocument.Create();
        AddDropCap(document, "margin", "O");
        document.AddParagraph("nce more.");

        var dropCap = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p > span.word-drop-cap-margin"));

        Assert.Equal("float:left;line-height:53pt;width:0;display:flex;justify-content:flex-end;white-space:nowrap;margin-left:-6pt", dropCap.GetAttribute("style"));
    }

    [Fact]
    public void DropCapWithNoParagraphAfterItKeepsItsLetters() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "Z");

        var paragraph = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("p"));

        Assert.Equal("Z", paragraph.TextContent);
        Assert.Empty(paragraph.QuerySelectorAll(".word-drop-cap"));
    }

    [Fact]
    public void DropCapBeforeATableKeepsItsLettersInPlace() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "T");
        document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Cell";
        document.AddParagraph("After the table.");

        var body = new HtmlParser().ParseDocument(document.ToHtml()).Body!;

        Assert.Equal("T", body.QuerySelector("p")!.TextContent);
        Assert.Empty(body.QuerySelectorAll(".word-drop-cap"));
    }

    private static void AddDropCap(WordDocument document, string kind, string letter) {
        WordParagraph dropCap = document.AddParagraph(letter);
        dropCap.LineSpacingBefore = OfficeLength.Zero;
        var paragraphProperties = dropCap.Node().WChild("pPr");
        var frame = paragraphProperties.Append(paragraphProperties.CreateElement(WordXml.W, "framePr"));
        frame.SetAttribute(WordXml.W, "dropCap", kind);
        frame.SetAttribute(WordXml.W, "lines", "3");
        frame.SetAttribute(WordXml.W, "hSpace", "120");
        frame.SetAttribute(WordXml.W, "wrap", "around");
        var spacing = paragraphProperties.WChild("spacing");
        spacing.SetAttribute(WordXml.W, "line", "1060");
        spacing.SetAttribute(WordXml.W, "lineRule", "exact");
    }
}
