using AngleSharp.Html.Parser;
using OfficeIMO.Html;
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
    public void InitialJoinsTheFirstTextAfterAnEmptyRun() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "O");
        document.AddParagraph("").AddText("nce more");

        var html = new HtmlParser().ParseDocument(document.ToHtml());
        Assert.Equal("Once more", Assert.Single(html.QuerySelectorAll("p")).TextContent);
        Assert.Equal("O", html.QuerySelector(".word-drop-cap")!.TextContent);
    }

    [Fact]
    public void FramedListItemsAndHeadingsKeepTheirRoles() {
        using var document = WordDocument.Create();
        SetFrame(document.AddList(WordListStyle.Bulleted).AddItem("List item"), "drop");
        document.AddParagraph("After the list");
        AddDropCap(document, "drop", "Title").Style = WordParagraphStyle.Heading1;
        document.AddParagraph("After the heading");

        var html = new HtmlParser().ParseDocument(document.ToHtml());
        Assert.Equal("List item", Assert.Single(html.QuerySelectorAll("li")).TextContent);
        Assert.Equal("Title", Assert.Single(html.QuerySelectorAll("h1")).TextContent);
    }

    [Fact]
    public void AnUnnumberedInitialSeparatesTwoListGroups() {
        using var document = WordDocument.Create();
        var list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("First");
        AddDropCap(document, "drop", "S");
        list.AddItem("econd");

        var html = new HtmlParser().ParseDocument(document.ToHtml());
        Assert.Equal(new[] { "First", "Second" }, html.QuerySelectorAll("ul").Select(item => item.TextContent));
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

    [Fact]
    public void DropCapBeforeAHorizontalRuleKeepsItsLettersBeforeTheRule() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "R");
        document.AddParagraph().Borders.BottomStyle = WordBorderStyle.Single;
        document.AddParagraph("After the rule.");

        var body = new HtmlParser().ParseDocument(document.ToHtml()).Body!;

        Assert.Equal(new[] { "P", "HR", "P" }, body.Children.Select(child => child.TagName).ToArray());
        Assert.Equal("R", body.Children[0].TextContent);
        Assert.Empty(body.QuerySelectorAll(".word-drop-cap"));
    }

    [Fact]
    public void DropCapWithAStructuralBookmarkKeepsItsTarget() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "C").AddBookmark("section:chapter");
        document.AddParagraph("hapter one.");

        var body = new HtmlParser().ParseDocument(document.ToHtml()).Body!;

        Assert.Equal("C", Assert.Single(body.QuerySelectorAll("section#chapter")).TextContent);
    }

    [Fact]
    public void DropCapKeepsTheFrameParagraphStyleClass() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "S").Style = WordParagraphStyle.Title;
        document.AddParagraph("tyled initial.");

        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { IncludeParagraphClasses = true }));

        var dropCap = Assert.Single(html.QuerySelectorAll("p > span.word-drop-cap"));
        Assert.Contains("Title", dropCap.ClassList);
        Assert.Contains(html.QuerySelectorAll("style"), style => style.TextContent.Contains(".Title {", StringComparison.Ordinal));
    }

    [Fact]
    public void DropCapLettersTakeTheExportFontInsideAHeading() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "H");
        document.AddParagraph("eading text.").Style = WordParagraphStyle.Heading1;

        var html = new HtmlParser().ParseDocument(document.ToHtml(new WordHtmlExportOptions { FontFamily = "Arial" }));

        var dropCap = Assert.Single(html.QuerySelectorAll("h1 > span.word-drop-cap"));
        Assert.Contains(dropCap.QuerySelectorAll("span"), span => (span.GetAttribute("style") ?? string.Empty).Contains("Arial", StringComparison.Ordinal));
    }

    [Fact]
    public void FrameWithATextBoxKeepsTheBoxOutsideTheFollowingParagraph() {
        using var document = WordDocument.Create();
        AddDropCap(document, "drop", "A").AddTextBox("Boxed", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
        document.AddParagraph("fter the initial.");

        var body = new HtmlParser().ParseDocument(document.ToHtml()).Body!;

        Assert.Equal("Boxed", Assert.Single(body.QuerySelectorAll(".officeimo-textbox")).TextContent.Trim());
        Assert.Contains(body.QuerySelectorAll("p"), p => p.TextContent == "fter the initial.");
        Assert.Empty(body.QuerySelectorAll(".word-drop-cap"));
    }

    [Fact]
    public void FramedFigureContentStaysSeparateFromItsCaption() {
        using var document = HtmlConversionDocument.Parse("<figure><p>A</p><figcaption>Letter</figcaption></figure>")
            .ToWord(new HtmlWordExportOptions());
        SetFrame(document.Paragraphs.First(p => p.Text == "A"), "drop");

        var figure = Assert.Single(new HtmlParser().ParseDocument(document.ToHtml()).QuerySelectorAll("figure"));
        Assert.Equal("A", figure.QuerySelector("p")!.TextContent.Trim());
        Assert.Equal("Letter", figure.QuerySelector("figcaption")!.TextContent.Trim());
    }

    internal static WordParagraph AddDropCap(WordDocument document, string kind, string letter) =>
        SetFrame(document.AddParagraph(letter), kind);

    private static WordParagraph SetFrame(WordParagraph dropCap, string kind) {
        dropCap.SpacingBefore = OfficeLength.Zero;
        var paragraphProperties = dropCap.Node().WChild("pPr");
        var frame = paragraphProperties.Append(paragraphProperties.CreateElement(WordXml.W, "framePr"));
        frame.SetAttribute(WordXml.W, "dropCap", kind);
        frame.SetAttribute(WordXml.W, "lines", "3");
        frame.SetAttribute(WordXml.W, "hSpace", "120");
        frame.SetAttribute(WordXml.W, "wrap", "around");
        var spacing = paragraphProperties.WChild("spacing");
        spacing.SetAttribute(WordXml.W, "line", "1060");
        spacing.SetAttribute(WordXml.W, "lineRule", "exact");
        return dropCap;
    }
}
