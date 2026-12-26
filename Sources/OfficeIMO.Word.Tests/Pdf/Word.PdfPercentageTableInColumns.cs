using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word sizes the table from the narrowest column of its section, wherever the table stands.
    [Theory]
    [InlineData(5400, 3600)]
    [InlineData(3600, 5400)]
    public void SaveAsPdf_PercentageTableInUnequalColumnsUsesTheNarrowestColumn(int first, int second) {
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:r><w:t>Text</w:t></w:r></w:p><w:p><w:r><w:br w:type=\"column\"/></w:r></w:p>" +
            "<w:tbl><w:tblPr><w:tblW w:w=\"5000\" w:type=\"pct\"/><w:tblCellMar><w:left w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"0\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"1800\"/><w:gridCol w:w=\"1800\"/></w:tblGrid><w:tr>" +
            "<w:tc><w:tcPr><w:tcW w:w=\"2500\" w:type=\"pct\"/></w:tcPr><w:p><w:r><w:t>LEFT</w:t></w:r></w:p></w:tc>" +
            "<w:tc><w:tcPr><w:tcW w:w=\"2500\" w:type=\"pct\"/></w:tcPr><w:p><w:r><w:t>RIGHT</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>",
            sectionXml: "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" +
                "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"" + first + "\" w:space=\"360\"/><w:col w:w=\"" + second + "\"/></w:cols>");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        double Left(string text) => Assert.Single(words, word => word.Text == text).Letters[0].StartBaseLine.X;
        Assert.Equal(90D, Left("RIGHT") - Left("LEFT"), 0);
    }
}
