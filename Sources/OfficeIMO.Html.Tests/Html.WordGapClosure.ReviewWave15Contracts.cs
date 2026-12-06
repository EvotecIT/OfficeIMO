using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlWordGapClosure {
    [Fact]
    public void HtmlToWord_StylesheetBlockImageStartsItsOwnParagraph() {
        string html = $$"""
            <style>.hero { display:block; }</style>
            <body>before<img class="hero" src="data:image/png;base64,{{ValidPng}}" alt="Hero">after</body>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordParagraph before = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "before");
        WordParagraph image = Assert.Single(
            document.Paragraphs,
            paragraph => WordPackageFixture.Xml(paragraph).Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Any());
        WordParagraph after = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "after");

        Assert.NotEqual(before.ParagraphNode, image.ParagraphNode);
        Assert.NotEqual(image.ParagraphNode, after.ParagraphNode);
        Assert.NotEqual(before.ParagraphNode, after.ParagraphNode);
    }

    [Fact]
    public void HtmlToWord_TableOnlyContainerFramesTheTableWithoutAnEmptyParagraph() {
        const string html = """
            <div style="background-color:#abcdef;border:2px solid #123456">
              <table><tr><td>First</td><td>Second</td></tr></table>
            </div>
            """;

        using WordDocument document = HtmlConversionDocument.Parse(html).ToWord();
        WordTable table = Assert.Single(document.Sections[0].Tables);
        WordTableCell first = table.Rows[0].Cells[0];
        WordTableCell last = table.Rows[0].Cells[1];

        Assert.Empty(document.Sections[0].Paragraphs);
        Assert.Equal(OfficeColor.Parse("ABCDEF"), first.ShadingFillColor);
        Assert.Equal(OfficeColor.Parse("ABCDEF"), last.ShadingFillColor);
        Assert.Equal(WordBorderStyle.Single, first.Borders.TopStyle);
        Assert.Equal(WordBorderStyle.Single, first.Borders.LeftStyle);
        Assert.Equal(WordBorderStyle.Single, last.Borders.TopStyle);
        Assert.Equal(WordBorderStyle.Single, last.Borders.RightStyle);
        Assert.Equal(OfficeColor.Parse("123456"), first.Borders.LeftColor);
        Assert.Equal(OfficeColor.Parse("123456"), last.Borders.RightColor);
    }
}
