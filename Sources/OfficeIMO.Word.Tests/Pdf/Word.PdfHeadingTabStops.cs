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

    [Fact]
    public void SaveAsPdf_WrappedHeadingLinesStartAtTheHangingIndent() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:ind w:left=\"900\" w:hanging=\"800\"/></w:pPr>" +
            "<w:r><w:t>27.</w:t></w:r><w:r><w:tab/><w:t>First</w:t></w:r><w:r><w:br/><w:t>Second</w:t></w:r></w:p>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        double Left(string text) => Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.X;
        Assert.Equal(new[] { 77D, 117D, 117D }, new[] { Left("27."), Left("First"), Left("Second") }.Select(x => Math.Round(x)));
    }
}
