using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A header has no pages to break, so Word draws a page break in a header paragraph as a new line and keeps
    // the paragraph's own indent.
    [Fact]
    public void SaveAsPdf_PageBreakInAHeaderParagraphStartsANewIndentedLine() {
        using WordDocument document = WordDocument.Create();
        _ = document.PageSetup.Header;
        WordParagraph header = RequireSectionHeader(document, 0, HeaderFooterValues.Default).AddParagraph("TITLE");
        header.IndentationBefore = OfficeIMO.OfficeLength.Points(72);
        header.AddBreak(WordBreakType.Page);
        header.AddText("SUBTITLE");
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        var words = pdf.GetPage(1).GetWords();
        var title = Assert.Single(words, word => word.Text == "TITLE").BoundingBox;
        var subtitle = Assert.Single(words, word => word.Text == "SUBTITLE").BoundingBox;
        var body = Assert.Single(words, word => word.Text == "BODY").BoundingBox;
        Assert.Equal(title.Left, subtitle.Left, 1);
        Assert.Equal(72D + 72D, title.Left, 1);
        Assert.True(subtitle.Top < title.Bottom, "The text after the break starts a new line.");
        Assert.True(body.Top < subtitle.Bottom, "The body follows the header.");
    }
}
