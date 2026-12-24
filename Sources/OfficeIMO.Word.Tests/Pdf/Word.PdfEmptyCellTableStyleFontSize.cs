using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // An empty paragraph takes the font size of the table style, as text in the table does, also when the document's
    // default size is larger. An empty cell then leaves the row as high as its text needs.
    [Fact]
    public void SaveAsPdf_EmptyCellUsesTheTableStyleFontSize() {
        double withText = MeasureTableStyleRow("<w:r><w:t>Text</w:t></w:r>");
        Assert.InRange(withText, 6D, 9D);
        Assert.Equal(withText, MeasureTableStyleRow(string.Empty), 2);
    }

    private static double MeasureTableStyleRow(string secondCell) {
        string row = "<w:tr>" + StoredGridCell(3000, "Marker") + "<w:tc><w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr><w:p>" + secondCell + "</w:p></w:tc></w:tr>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblStyle w:val=\"SmallText\"/><w:tblW w:w=\"6000\" w:type=\"dxa\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"3000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>" + row + row + "</w:tbl><w:p/>");
        WordPartXml.EditStyles(document, styles => styles.Append(new Style(
            "<w:style xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:type=\"table\" w:styleId=\"SmallText\">" +
            "<w:name w:val=\"Small Text\"/><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:rPr><w:sz w:val=\"12\"/></w:rPr></w:style>")));
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var markers = pdf.GetPage(1).Letters.Where(letter => letter.Value == "M").ToArray();
        return markers[0].StartBaseLine.Y - markers[1].StartBaseLine.Y;
    }
}
