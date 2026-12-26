using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Formatting that Word text takes from its styles, and page breaks, reach the exported page.</summary>
public class HtmlWordToHtmlStyleFormatting {
    private const string Namespace = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    [Fact]
    public void ParagraphStyleFormattingIsWrittenWithTheParagraph() {
        IElement paragraph = Export("Note",
            "<w:pPr><w:pBdr><w:left w:val=\"single\" w:sz=\"24\" w:space=\"6\" w:color=\"ED7D31\"/></w:pBdr><w:shd w:val=\"clear\" w:fill=\"FFF2CC\"/>" +
            "<w:ind w:left=\"720\" w:right=\"360\" w:firstLine=\"240\"/><w:jc w:val=\"center\"/></w:pPr>" +
            "<w:rPr><w:b/><w:i/><w:caps/><w:color w:val=\"833C0B\"/><w:spacing w:val=\"20\"/><w:sz w:val=\"36\"/></w:rPr>").QuerySelector("p")!;

        string style = paragraph.GetAttribute("style")!;
        foreach (string declaration in new[] {
                     "text-align:center", "font-size:18pt", "font-weight:bold", "font-style:italic", "text-transform:uppercase", "letter-spacing:1pt",
                     "color:#833c0b", "background-color:#fff2cc", "border-left:3pt solid #ed7d31", "margin-left:27pt", "margin-right:18pt", "text-indent:12pt" }) {
            Assert.Contains(declaration, style.Split(';'));
        }
    }

    [Fact]
    public void ATitleWithALineBelowKeepsItsWordsAfterAnEmptyFirstRun() {
        IElement paragraph = Export("Title", "<w:pPr><w:pBdr><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:themeColor=\"accent1\"/></w:pBdr></w:pPr>",
            emptyFirstRun: true).QuerySelector("p")!;

        Assert.Equal("text", paragraph.TextContent);
        Assert.Matches("border-bottom:1pt solid #(?!000000)", paragraph.GetAttribute("style"));
    }

    [Fact]
    public void AParagraphWithALineBelowAndOnlyANoteKeepsTheNote() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        paragraph.Borders.BottomStyle = WordBorderStyle.Single;
        paragraph.AddFootnote("The note");

        Assert.Contains("The note", document.ToHtml());
    }

    [Fact]
    public void AStyledListItemKeepsItsLookOffTheItemsInsideIt() {
        IDocument page = Export("Item", "<w:pPr><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:color w:val=\"00B050\"/></w:rPr>", properties: new W.NumberingProperties(
            new W.NumberingLevelReference { Val = 0 }, new W.NumberingId { Val = 1 }));

        IElement item = page.QuerySelector("li")!;
        Assert.Equal("text-align:center", item.GetAttribute("style"));
        Assert.Equal("color:#00b050", item.QuerySelector("span")!.GetAttribute("style"));
    }

    [Theory]
    [InlineData("", "<strong>text</strong>")]
    // Bold in both styles cancels out, as in Word.
    [InlineData("<w:rPr><w:b/></w:rPr>", "<span style=\"font-weight:normal\">text</span>")]
    public void CharacterStyleBoldCombinesWithTheParagraphStyle(string paragraphStyle, string expected) =>
        Assert.Equal(expected, Export("Lead", paragraphStyle, new W.RunProperties(new W.RunStyle { Val = "Loud" })).QuerySelector("p")!.InnerHtml);

    [Fact]
    public void CharacterStyleUnderlineAndPositionReplaceTheParagraphStyles() =>
        Assert.Equal("<sub>text</sub>", Export("Lead", "<w:rPr><w:u w:val=\"single\"/><w:vertAlign w:val=\"superscript\"/></w:rPr>",
            new W.RunProperties(new W.RunStyle { Val = "Low" })).QuerySelector("p")!.InnerHtml);

    [Theory]
    [InlineData(OfficeHtmlShell.Document, null)]
    // A fragment has no heading rule of the document, so the heading carries its look.
    [InlineData(OfficeHtmlShell.Fragment, "text-align:center;font-size:22pt;font-weight:normal;color:#c00000")]
    public void HeadingsFollowTheDocumentsHeadingStyle(OfficeHtmlShell shell, string? inline) {
        IDocument page = Export("Heading1", "<w:pPr><w:spacing w:before=\"240\" w:after=\"60\"/><w:jc w:val=\"center\"/></w:pPr><w:rPr><w:b w:val=\"0\"/><w:color w:val=\"C00000\"/><w:sz w:val=\"44\"/></w:rPr>", shell: shell);

        Assert.Equal(inline, page.QuerySelector("h1")!.GetAttribute("style"));
        if (inline == null) Assert.Contains("h1{font-size:22pt;font-weight:normal;color:#c00000;margin-top:12pt;margin-bottom:3pt;text-align:center}", page.QuerySelector("style")!.TextContent);
    }

    [Fact]
    public void PageBreaksStartANewPageAndComeBackToWord() {
        IDocument page = Export("Chapter", "<w:pPr><w:pageBreakBefore/></w:pPr>", breakInText: true);

        IElement paragraph = page.QuerySelector("p")!;
        Assert.Equal("break-before:page", paragraph.GetAttribute("style"));
        const string marker = "<span class=\"word-page-break\" style=\"display:block;break-after:page\"></span>";
        Assert.Equal("text" + marker + marker + "next page", paragraph.InnerHtml);

        using WordDocument imported = HtmlConversionDocument.Parse(page.DocumentElement.OuterHtml).ToWord();
        IElement again = new HtmlParser().ParseDocument(imported.ToHtml()).QuerySelector("p")!;
        Assert.Contains("break-before:page", again.GetAttribute("style"));
        Assert.Equal(2, again.QuerySelectorAll("span.word-page-break").Length);
        Assert.Equal("textnext page", again.TextContent);
    }

    private static IDocument Export(string styleId, string styleContent, W.RunProperties? run = null, W.NumberingProperties? properties = null, bool breakInText = false, bool emptyFirstRun = false,
        OfficeHtmlShell shell = OfficeHtmlShell.Document) {
        using var source = WordDocument.Create();
        source.AddParagraph("text");
        source.AddList(WordListStyle.Numbered).AddItem("other");
        using WordDocument edited = WordPackageFixture.Edit(source, package => {
            W.Styles styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
            foreach (W.Style existing in styles.Elements<W.Style>().Where(style => style.StyleId == styleId).ToArray()) existing.Remove();
            string name = styleId == "Heading1" ? "heading 1" : styleId;
            styles.Append(new W.Style($"<w:style {Namespace} w:type=\"paragraph\" w:styleId=\"{styleId}\"><w:name w:val=\"{name}\"/>{styleContent}</w:style>"));
            styles.Append(new W.Style($"<w:style {Namespace} w:type=\"character\" w:styleId=\"Loud\"><w:name w:val=\"Loud\"/><w:rPr><w:b/></w:rPr></w:style>"));
            styles.Append(new W.Style($"<w:style {Namespace} w:type=\"character\" w:styleId=\"Low\"><w:name w:val=\"Low\"/><w:rPr><w:u w:val=\"none\"/><w:vertAlign w:val=\"subscript\"/></w:rPr></w:style>"));

            W.Body body = package.MainDocumentPart.Document!.Body!;
            foreach (W.Paragraph other in body.Elements<W.Paragraph>().Skip(1).ToArray()) other.Remove();
            W.Paragraph paragraph = body.Elements<W.Paragraph>().First();
            var paragraphProperties = new W.ParagraphProperties(new W.ParagraphStyleId { Val = styleId });
            if (properties != null) paragraphProperties.Append(properties);
            var text = new W.Run(new W.Text("text"));
            if (run != null) text.RunProperties = run;
            if (breakInText) text.Append(new W.Break { Type = W.BreakValues.Page }, new W.Break { Type = W.BreakValues.Page }, new W.Text("next page"));
            paragraph.RemoveAllChildren();
            paragraph.Append(paragraphProperties);
            if (emptyFirstRun) paragraph.Append(new W.Run(new W.Text(string.Empty)));
            paragraph.Append(text);
        });
        return new HtmlParser().ParseDocument(edited.ToHtml(new WordHtmlExportOptions { DocumentOutput = { Shell = shell } }));
    }
}
