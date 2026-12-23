using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // When a row breaks across pages, Word gives the part on the next page the row's minimum height again.
    [Fact]
    public void SaveAsPdf_RowContinuedOnTheNextPageKeepsItsMinimumHeight() {
        double plain = ContinuedRowFollowingBaseline(null), minimum = ContinuedRowFollowingBaseline("<w:trPr><w:trHeight w:val=\"1000\"/></w:trPr>");
        // One 12 point line continues without the minimum; with it the continuation is 50 points tall.
        Assert.InRange(plain - minimum, 34D, 40D);
    }

    private static double ContinuedRowFollowingBaseline(string? rowProperties) {
        const string spacing = "<w:pPr><w:widowControl w:val=\"0\"/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr>";
        string Line(string text) => "<w:p>" + spacing + "<w:r><w:t>" + text + "</w:t></w:r></w:p>";
        // The page holds 20 exact 12 point lines: 15 before the table, then five of the row's six.
        using WordDocument document = LoadReviewMarkupDocument(string.Concat(Enumerable.Repeat(Line("Filler"), 15)) +
            "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>" +
            rowProperties + "<w:tc>" + string.Concat(Enumerable.Range(1, 6).Select(line => Line("Row" + line))) + "</w:tc></w:tr></w:tbl>" + Line("After"),
            sectionXml: "<w:pgSz w:w=\"12240\" w:h=\"6250\"/><w:pgMar w:top=\"720\" w:right=\"1440\" w:bottom=\"720\" w:left=\"1440\" w:header=\"300\" w:footer=\"300\" w:gutter=\"0\"/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        var words = pdf.GetPage(2).GetWords().ToArray();
        Assert.Equal(new[] { "Row6", "After" }, words.Select(word => word.Text));
        return words[1].Letters[0].StartBaseLine.Y;
    }
}
