using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // The cells ask for 9000 twips in a table of 6000. Word shares them again in an automatic table. For a fixed one the
    // grid that Word saved is the record of how it shared them.
    [Theory]
    [InlineData("autofit", 4500, 150D)]
    [InlineData("fixed", 4500, 100D)]
    // These cells fit the table, so a grid that disagrees was left behind by another program.
    [InlineData("autofit", 3000, 150D)]
    [InlineData("fixed", 3000, 150D)]
    public void SaveAsPdf_SavedGridSharesATableWhoseCellsAskForMoreThanItHas(string layout, int cellWidth, double expected) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/><w:tblLayout w:type=\"" + layout + "\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>" +
            StoredGridCell(cellWidth, "L") + StoredGridCell(cellWidth, "R") + "</w:tr></w:tbl><w:p/>");
        Assert.InRange(StoredGridOffset(document, "L", "R"), expected - .5D, expected + .5D);
    }

    [Fact]
    public void SaveAsPdf_SavedGridGivesWayToALongerWord() {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"800\"/><w:gridCol w:w=\"5200\"/></w:tblGrid><w:tr>" +
            StoredGridCell(4500, "Incomprehensibilities") + StoredGridCell(4500, "R") + "</w:tr></w:tbl><w:p/>");
        Assert.True(StoredGridOffset(document, "Incomprehensibilities", "R") > 80D);
    }

    private static string StoredGridCell(int width, string text) =>
        "<w:tc><w:tcPr><w:tcW w:w=\"" + width + "\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>";

    private static double StoredGridOffset(WordDocument document, string first, string second) {
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().ToArray();
        return Assert.Single(words, word => word.Text == second).Letters[0].StartBaseLine.X -
            Assert.Single(words, word => word.Text == first).Letters[0].StartBaseLine.X;
    }
}
