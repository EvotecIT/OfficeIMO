using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Up to Word 2010 layout, a floating table's position places the text of its first cell. From Word 2013 on it
    // places the table's edge. A centered table is placed by its edges in both.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, "", 0D)]
    [InlineData(WordCompatibilityMode.Word2013, "", 5.4D)]
    [InlineData(WordCompatibilityMode.Word2010, "w:tblpXSpec=\"center\"", 5.4D)]
    public void SaveAsPdf_FloatingTablePositionPlacesCellTextInOlderLayouts(WordCompatibilityMode mode, string alignment, double expected) {
        // The table is as wide as the text area, so centering it puts its left edge on the margin.
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpY=\"1\" " + alignment + "/><w:tblW w:w=\"9360\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/>" +
            "<w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"9360\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Marker</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>");
        document.CompatibilitySettings.CompatibilityMode = mode;
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        // Word reaches 0.75 points past a borderless table's right edge, which moves a centered one half of that.
        Assert.InRange(Assert.Single(pdf.GetPage(1).GetWords()).Letters[0].StartBaseLine.X - 72D, expected - 0.5D, expected + 0.5D);
    }
}
