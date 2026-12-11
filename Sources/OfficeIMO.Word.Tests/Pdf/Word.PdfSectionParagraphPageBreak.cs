using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A page break in the paragraph that ends a section adds no page of its own when the next section starts
    // on a new page: the section break starts that page.
    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:t>MARK</w:t></w:r>")]
    public void SaveAsPdf_PageBreakInASectionParagraphAddsNoEmptyPage(string textBeforeBreak) {
        string body =
            "<w:p><w:r><w:t>BEFORE</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr></w:pPr>" +
            textBeforeBreak + "<w:r><w:br w:type=\"page\"/></w:r></w:p>" +
            "<w:p><w:r><w:t>AFTER</w:t></w:r></w:p>";
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("BEFORE", pdf.GetPage(1).Text);
        Assert.Contains("AFTER", pdf.GetPage(2).Text);
    }
}
