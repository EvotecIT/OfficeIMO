using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word does not break pages inside a table cell, and page breaks before any content of the cell paragraph take
    // no line: the cell text sits where it would without them.
    [Theory]
    [InlineData("<w:r><w:br w:type=\"page\"/></w:r>")]
    [InlineData("<w:r><w:lastRenderedPageBreak/><w:br w:type=\"page\"/></w:r><w:r><w:br w:type=\"page\"/></w:r>")]
    [InlineData("<w:r><w:t></w:t><w:br w:type=\"page\"/></w:r>")]
    public void SaveAsPdf_PageBreaksBeforeCellTextTakeNoLine(string leadingBreaks) {
        double[] plain = ExportCellTextBaselines("");
        double[] broken = ExportCellTextBaselines(leadingBreaks);
        Assert.Equal(1, broken[0]);
        Assert.Equal(plain[1], broken[1], 1);
    }

    // Only the leading page break goes: a line break after it in the same run still starts a new line.
    [Fact]
    public void SaveAsPdf_LineBreakAfterALeadingCellPageBreakStays() {
        double[] plain = ExportCellTextBaselines("");
        double[] broken = ExportCellTextBaselines("<w:r><w:br w:type=\"page\"/><w:br/></w:r>");
        Assert.InRange(plain[1] - broken[1], 10D, 20D);
    }

    private static double[] ExportCellTextBaselines(string leadingRuns) {
        string body = "<w:p><w:r><w:t>ABOVE</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
            "<w:p>" + leadingRuns + "<w:r><w:t>TEXT</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var page = pdf.GetPage(1);
        return new[] { (double)pdf.NumberOfPages, Assert.Single(page.GetWords(), word => word.Text == "TEXT").BoundingBox.Bottom };
    }
}
