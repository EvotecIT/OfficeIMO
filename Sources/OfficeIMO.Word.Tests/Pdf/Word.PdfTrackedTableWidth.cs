using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // After a tracked change of the width of a table that was fixed, the grid mixes old and new column edges. Word lays the cells out
    // at their current widths, unless the grid is wider than the table; then the grid itself is used.
    [Theory]
    [InlineData("w:w=\"0\" w:type=\"auto\"", 3000, 3000, 1000, 100D)]
    [InlineData("w:w=\"6000\" w:type=\"dxa\"", 3000, 3000, 4000, 100D)]
    [InlineData("w:w=\"6000\" w:type=\"dxa\"", 3000, 5000, 4000, 150D)]
    // A word that needs more room breaks instead of widening the column.
    [InlineData("w:w=\"0\" w:type=\"auto\"", 3000, 3000, 9000, 100D)]
    public void SaveAsPdf_TrackedTableWidthRefitsTheCurrentCells(string width, int firstGrid, int secondGrid, int secondCell, double expected) {
        string first = secondCell == 9000 ? new string('n', 30) : "L";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW " + width + "/><w:tblPrChange w:id=\"1\" w:author=\"A\"><w:tblPr>" +
            "<w:tblW w:w=\"8000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr></w:tblPrChange></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"" + firstGrid + "\"/><w:gridCol w:w=\"" + secondGrid + "\"/></w:tblGrid><w:tr>" +
            StoredGridCell(2000, first) + StoredGridCell(secondCell, "R") + "</w:tr></w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(expected, Assert.Single(letters, letter => letter.Value == "R").StartBaseLine.X -
            letters.First(letter => letter.Value == first.Substring(0, 1)).StartBaseLine.X, 1);
    }

    // While a change of the columns is tracked, Word lays the table out on its saved grid, also when the layout is fixed
    // and the cells ask for other widths.
    [Theory]
    [InlineData("", 100D)]
    [InlineData("<w:tblGridChange w:id=\"1\"><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid></w:tblGridChange>", 200D)]
    public void SaveAsPdf_FixedTableWithTrackedColumnsKeepsItsSavedGrid(string change, double expected) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"2000\"/>" + change + "</w:tblGrid><w:tr>" +
            StoredGridCell(2000, "L") + StoredGridCell(4000, "R") + "</w:tr></w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(expected, Assert.Single(letters, letter => letter.Value == "R").StartBaseLine.X -
            Assert.Single(letters, letter => letter.Value == "L").StartBaseLine.X, 1);
    }

    // An automatic table keeps the columns Word saved for it when only its width has a tracked change. When its layout was
    // fixed before the change, the current cells count instead.
    [Theory]
    [InlineData("", 175D)]
    [InlineData("<w:tblLayout w:type=\"fixed\"/>", 100D)]
    public void SaveAsPdf_AutomaticTableWithTrackedWidthKeepsItsSavedColumns(string earlierLayout, double expected) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblPrChange w:id=\"1\" w:author=\"A\"><w:tblPr>" +
            "<w:tblW w:w=\"8000\" w:type=\"dxa\"/>" + earlierLayout + "</w:tblPr></w:tblPrChange></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"3500\"/><w:gridCol w:w=\"2000\"/><w:tblGridChange w:id=\"2\"><w:tblGrid><w:gridCol w:w=\"2000\"/>" +
            "<w:gridCol w:w=\"4000\"/></w:tblGrid></w:tblGridChange></w:tblGrid><w:tr>" +
            StoredGridCell(2000, "L") + StoredGridCell(2000, "R") + "</w:tr></w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(expected, Assert.Single(letters, letter => letter.Value == "R").StartBaseLine.X -
            Assert.Single(letters, letter => letter.Value == "L").StartBaseLine.X, 1);
    }
}
