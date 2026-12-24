using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // The opening word of a hanging paragraph has the wider first line to itself, so it doesn't widen its column by
    // the hanging indent. A later word can land on a continuation line and still does.
    [Theory]
    [InlineData("Word", false)]
    [InlineData("i Word", true)]
    public void SaveAsPdf_OpeningWordOfAHangingParagraphDoesNotWidenItsColumn(string text, bool widens) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"860\"/><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"860\" w:type=\"dxa\"/></w:tcPr>" +
            "<w:p><w:pPr><w:ind w:left=\"400\" w:hanging=\"400\"/></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>" +
            "<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>Next</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().ToArray();
        double column = Assert.Single(words, word => word.Text == "Next").Letters[0].StartBaseLine.X - words[0].Letters[0].StartBaseLine.X;
        if (widens) Assert.True(column > 50D, column.ToString(System.Globalization.CultureInfo.InvariantCulture));
        else Assert.Equal(43D, column, 1);
    }
}
