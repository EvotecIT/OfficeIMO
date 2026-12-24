using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // An automatic table grows past its own width for its longest words, but only up to the text area. Past that,
    // Word breaks the words inside their cells.
    [Fact]
    public void SaveAsPdf_LongWordsWidenAnAutomaticTableOnlyToTheTextArea() {
        string Cell(char letter) => StoredGridCell(1000, new string(letter, 40));
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"3000\" w:type=\"dxa\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr>" +
            Cell('n') + Cell('o') + Cell('u') + "</w:tr></w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToArray();
        Assert.Equal(120, letters.Length);
        Assert.InRange(letters.Max(letter => letter.EndBaseLine.X), 72D + 400D, 72D + 468D);
    }
}
