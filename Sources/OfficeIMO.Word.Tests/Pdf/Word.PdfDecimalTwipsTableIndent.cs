using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Some producers write twips with decimals. Word reads the whole part.
    [Theory]
    [InlineData("-108.0", -5.4D)]
    [InlineData("100.9", 5D)]
    public void SaveAsPdf_TableIndentReadsTheWholePartOfDecimalTwips(string indent, double expected) {
        double plain = DecimalTwipsTableLeft("0"), indented = DecimalTwipsTableLeft(indent);
        Assert.Equal(expected, indented - plain, 2);
    }

    private static double DecimalTwipsTableLeft(string indent) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"3000\" w:type=\"dxa\"/><w:tblInd w:w=\"" + indent + "\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Marker</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        return Assert.Single(pdf.GetPage(1).GetWords()).Letters[0].StartBaseLine.X;
    }
}
