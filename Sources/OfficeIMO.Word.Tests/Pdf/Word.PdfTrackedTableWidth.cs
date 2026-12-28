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

    // The change of an automatic table's width alone does not stop Word from fitting its columns, whatever grid it saved.
    // It does when the layout was fixed before the change, unless the table has deleted rows, whose widths count too.
    [Theory]
    [InlineData("", 30, "", null)]
    [InlineData("<w:tblLayout w:type=\"fixed\"/>", 30, "", 100D)]
    [InlineData("<w:tblLayout w:type=\"fixed\"/>", 1, "3000", 150D)]
    public void SaveAsPdf_AutomaticTableWithTrackedWidthFitsItsColumns(string earlierLayout, int letterCount, string deletedCell, double? expected) {
        const string revision = "w:author=\"A\" w:date=\"2020-01-01T00:00:00Z\"";
        string deletedRow = deletedCell.Length == 0 ? "" : "<w:tr><w:trPr><w:del w:id=\"5\" " + revision + "/></w:trPr>" +
            StoredGridCell(int.Parse(deletedCell, System.Globalization.CultureInfo.InvariantCulture), "") + StoredGridCell(2000, "") + "</w:tr>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/><w:tblPrChange w:id=\"1\" " + revision + "><w:tblPr>" +
            "<w:tblW w:w=\"8000\" w:type=\"dxa\"/>" + earlierLayout + "</w:tblPr></w:tblPrChange></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"2500\"/><w:gridCol w:w=\"3500\"/><w:tblGridChange w:id=\"2\"><w:tblGrid><w:gridCol w:w=\"2000\"/>" +
            "<w:gridCol w:w=\"4000\"/></w:tblGrid></w:tblGridChange></w:tblGrid><w:tr>" +
            StoredGridCell(2000, new string('n', letterCount)) + StoredGridCell(2000, "R") + "</w:tr>" + deletedRow + "</w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters;
        double distance = Assert.Single(letters, letter => letter.Value == "R").StartBaseLine.X - letters.First(letter => letter.Value == "n").StartBaseLine.X;
        // Without an exact width, the first column is at least as wide as its long word.
        if (expected is double width) Assert.Equal(width, distance, 1);
        else Assert.True(distance > 120D, "The first column is " + distance + " points wide.");
    }
}
