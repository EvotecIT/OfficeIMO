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

    // The rest of the row leaves room for the notes it refers to before it takes its minimum height.
    [Fact]
    public void SaveAsPdf_RowContinuedOnTheNextPageLeavesRoomForItsFootnote() {
        const string spacing = "<w:pPr><w:widowControl w:val=\"0\"/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr>";
        string Line(string text, string? end = null) => "<w:p>" + spacing + "<w:r><w:t>" + text + "</w:t></w:r>" + end + "</w:p>";
        // The page holds 20 lines, so the row's last line continues; its minimum height is all but five points of a page.
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr>" +
            "<w:trPr><w:trHeight w:val=\"4700\"/></w:trPr><w:tc>" + string.Concat(Enumerable.Range(1, 20).Select(line => Line("Row" + line))) +
            Line("Last", "<w:r><w:footnoteReference w:id=\"1\"/></w:r>") + "</w:tc></w:tr></w:tbl>" + Line("After"),
            footnotesXml: "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p>" + spacing + "<w:r><w:separator/></w:r></w:p></w:footnote>" +
                "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
                "<w:footnote w:id=\"1\">" + Line("Note") + "</w:footnote>",
            sectionXml: "<w:pgSz w:w=\"12240\" w:h=\"6250\"/><w:pgMar w:top=\"720\" w:right=\"1440\" w:bottom=\"720\" w:left=\"1440\" w:header=\"300\" w:footer=\"300\" w:gutter=\"0\"/>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        int Page(string text) => Assert.Single(pdf.GetPages(), page => page.GetWords().Any(word => word.Text.StartsWith(text, StringComparison.Ordinal))).Number;
        Assert.Equal(2, Page("Last"));
        Assert.Equal(2, Page("Note"));
        Assert.Equal(3, Page("After"));
    }

    // The last row of a merged cell cuts its text at an exact height. A reference on a line above the cut keeps its note, although
    // widow control would not leave the paragraph's lines apart on two pages.
    [Fact]
    public void SaveAsPdf_MergedCellThatEndsInAnExactRowKeepsTheNotesOfItsVisibleLines() {
        const string spacing = "<w:pPr><w:widowControl/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr>";
        string Line(string text, string? end = null) => "<w:p>" + spacing + "<w:r><w:t>" + text + "</w:t></w:r>" + end + "</w:p>";
        string Cell(string merge, string content) => "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>" + merge + "</w:tcPr>" + content + "</w:tc>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            "<w:tr>" + Cell("<w:vMerge w:val=\"restart\"/>", Line("First", "<w:r><w:footnoteReference w:id=\"1\"/></w:r><w:r><w:br/><w:t>Second</w:t><w:br/><w:t>Third</w:t></w:r>")) + Cell("", Line("Beside")) + "</w:tr>" +
            "<w:tr><w:trPr><w:trHeight w:val=\"300\" w:hRule=\"exact\"/></w:trPr>" + Cell("<w:vMerge/>", "<w:p/>") + Cell("", Line("Below")) + "</w:tr></w:tbl>" + Line("After"),
            footnotesXml: "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p>" + spacing + "<w:r><w:separator/></w:r></w:p></w:footnote>" +
                "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
                "<w:footnote w:id=\"1\">" + Line("Note") + "</w:footnote>");
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        string[] words = Assert.Single(pdf.GetPages()).GetWords().Select(word => word.Text).ToArray();
        Assert.Single(words, word => word.StartsWith("First", StringComparison.Ordinal));
        Assert.Single(words, word => word.EndsWith("Note", StringComparison.Ordinal));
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
