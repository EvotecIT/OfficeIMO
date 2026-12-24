using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_HeadingTextAlignsAtItsRightTabStop() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:tabs><w:tab w:val=\"right\" w:pos=\"8000\"/></w:tabs><w:ind w:left=\"400\"/></w:pPr>" +
            "<w:r><w:t>Period</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Frequency</w:t></w:r></w:p>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var word = Assert.Single(pdf.GetPage(1).GetWords(), candidate => candidate.Text == "Frequency");
        // Tab positions count from the page margin, not from the heading's indent.
        Assert.Equal(72D + 400D, word.Letters[word.Letters.Count - 1].EndBaseLine.X, 1);
    }
}
