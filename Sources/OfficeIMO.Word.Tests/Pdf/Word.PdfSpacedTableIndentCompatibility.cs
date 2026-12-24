using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Up to Word 2010 layout, the indent of a table with cell spacing places the text of its first cell. From Word
    // 2013 on it places the table's edge, and the text follows after the spacing (twice 2 points) and the margin.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, 20D)]
    [InlineData(WordCompatibilityMode.Word2013, 29.4D)]
    public void SaveAsPdf_SpacedTableIndentPlacesCellTextInOlderLayouts(WordCompatibilityMode mode, double expected) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/><w:tblCellSpacing w:w=\"40\" w:type=\"dxa\"/><w:tblInd w:w=\"400\" w:type=\"dxa\"/>" +
            "<w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>" + StoredGridCell(4000, "Marker") + "</w:tr></w:tbl><w:p/>");
        document.CompatibilitySettings.CompatibilityMode = mode;
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(expected, pdf.GetPage(1).Letters[0].StartBaseLine.X - 72D, 1);
    }
}
