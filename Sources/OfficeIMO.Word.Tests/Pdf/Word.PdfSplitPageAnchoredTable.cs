using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word breaks a page-anchored table as it would in the text, here after six rows of 100 points, and places those
    // rows at the table's own offset, moved up only to end on the page. Word 2013 layout then takes the
    // rows that end below the bottom margin to the next page; earlier layouts keep them.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 3000, 5, 150D)]
    [InlineData(WordCompatibilityMode.Word2010, 3000, 6, 150D)]
    [InlineData(WordCompatibilityMode.Word2013, 4000, 5, 192D)]
    [InlineData(WordCompatibilityMode.Word2010, 4000, 6, 192D)]
    public void SaveAsPdf_PageAnchoredTableThatSplitsKeepsItsPlaceAndEndsOnThePage(WordCompatibilityMode mode, int offset, int firstPageRows, double top) {
        string rows = string.Concat(Enumerable.Range(1, 8).Select(row =>
            "<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"2000\" w:hRule=\"exact\"/></w:trPr><w:tc><w:p><w:r><w:t>ROW" + row + "</w:t></w:r></w:p></w:tc></w:tr>"));
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"" + offset + "\"/><w:tblW w:w=\"9360\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"9360\"/></w:tblGrid>" + rows + "</w:tbl><w:p/>");
        document.CompatibilitySettings.CompatibilityMode = mode;

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        List<(string Text, double Y)> Rows(int page) => pdf.GetPage(page).GetWords().Select(word => (word.Text, word.Letters[0].StartBaseLine.Y)).ToList();
        var first = Rows(1);
        var second = Rows(2);
        string[] all = Enumerable.Range(1, 8).Select(row => "ROW" + row).ToArray();
        Assert.Equal(all.Take(firstPageRows), first.Select(row => row.Text));
        Assert.Equal(all.Skip(firstPageRows), second.Select(row => row.Text));
        // The next page starts at the top margin, 72.
        Assert.Equal(top - 72D, second[0].Y - first[0].Y, 0);
    }

    // The text ends 10 points above the bottom margin, so no row fits below it. Word keeps the first row at the table's place.
    [Theory]
    [InlineData(3000)]
    [InlineData(13900)]
    public void SaveAsPdf_PageAnchoredTableWithoutRoomBelowTheTextKeepsItsFirstRowOnThePage(int offset) {
        string rows = string.Concat(Enumerable.Range(1, 40).Select(row =>
            "<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"800\" w:hRule=\"exact\"/></w:trPr><w:tc><w:p><w:r><w:t>ROW" + row + "</w:t></w:r></w:p></w:tc></w:tr>"));
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"12760\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>" +
            "<w:tbl><w:tblPr><w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"" + offset + "\"/><w:tblW w:w=\"3000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" + rows + "</w:tbl><w:p/>");
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        int[] counts = pdf.GetPages().Select(page => page.GetWords().Count(word => word.Text.StartsWith("ROW", StringComparison.Ordinal))).ToArray();
        Assert.Equal(new[] { 1, 16, 16, 7 }, counts);
    }

    // A 50-point row placed 22 points above the page's end moves up to end on the page.
    [Fact]
    public void SaveAsPdf_PageAnchoredTableBelowTheTextMovesUpToEndOnThePage() {
        double Baseline(int offset) {
            using WordDocument document = LoadReviewMarkupDocument(
                "<w:tbl><w:tblPr><w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"" + offset + "\"/><w:tblW w:w=\"4000\" w:type=\"dxa\"/></w:tblPr>" +
                "<w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val=\"1000\"/></w:trPr><w:tc><w:p><w:r><w:t>LOW</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
                "<w:p><w:r><w:t>Text</w:t></w:r></w:p>");
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
            return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "LOW").Letters[0].StartBaseLine.Y;
        }

        // The page is 15840 twips high, so the row's lowest top is 14840.
        Assert.Equal(Baseline(14840), Baseline(15400), 1);
    }

    // Only the first row fits between the table's place and the end of its part on this page. The second row needs more
    // room than that part has, or more than the text area, and goes on to the next page like a row of a table in the text.
    [Theory]
    [InlineData(3000, "<w:trHeight w:val=\"8000\" w:hRule=\"exact\"/>", 1, 2)]
    [InlineData(100, "<w:trHeight w:val=\"8000\" w:hRule=\"atLeast\"/>", 1, 2)]
    [InlineData(3000, "<w:trHeight w:val=\"14000\" w:hRule=\"exact\"/>", 1, 3)]
    [InlineData(3000, "<w:cantSplit/>", 45, 3)]
    public void SaveAsPdf_RowTallerThanItsPartOfAPageAnchoredTableGoesOnToTheNextPage(int offset, string properties, int lines, int lastRowPage) {
        string Row(string rowProperties, string text, int count = 1) => "<w:tr><w:trPr>" + rowProperties + "</w:trPr><w:tc>" + string.Concat(Enumerable.Repeat(
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"320\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>" + text + "</w:t></w:r></w:p>", count)) + "</w:tc></w:tr>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"10960\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>" +
            "<w:tbl><w:tblPr><w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"" + offset + "\"/><w:tblW w:w=\"3000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" + Row("<w:trHeight w:val=\"600\" w:hRule=\"exact\"/>", "FIRST") + Row(properties, "SECOND", lines) + Row("", "LAST") + "</w:tbl><w:p/>");
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        int Page(string text) => pdf.GetPages().First(page => page.GetWords().Any(word => word.Text == text)).Number;
        Assert.Equal((1, 2, lastRowPage), (Page("FIRST"), Page("SECOND"), Page("LAST")));
        Assert.Equal(lines, pdf.GetPages().Sum(page => page.GetWords().Count(word => word.Text == "SECOND")));
    }

    // Word draws floating tables over each other also where they forbid it, so the second table stays at its place and
    // its part on this page ends where that place asks for it.
    [Fact]
    public void SaveAsPdf_PageAnchoredTableOverAnotherKeepsItsPlaceAndItsRows() {
        string Floating(string name, int left, params int[] heights) =>
            "<w:tbl><w:tblPr><w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"page\" w:tblpX=\"" + left + "\" w:tblpY=\"5000\"/><w:tblOverlap w:val=\"never\"/><w:tblW w:w=\"3000\" w:type=\"dxa\"/>" +
            "<w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid>" + string.Concat(heights.Select((height, row) =>
                "<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"" + height * 20 + "\" w:hRule=\"exact\"/></w:trPr><w:tc><w:p><w:r><w:t>" + name + (row + 1) + "</w:t></w:r></w:p></w:tc></w:tr>")) + "</w:tbl><w:p/>";
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"11200\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>" +
            Floating("A", 1440, 100) + Floating("B", 2440, 40, 100));
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2010;

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        (int Page, double Y) At(string text) => pdf.GetPages().SelectMany(page => page.GetWords()
            .Where(word => word.Text == text).Select(word => (page.Number, word.Letters[0].StartBaseLine.Y))).Single();
        Assert.Equal(At("A1"), At("B1"));
        Assert.Equal(2, At("B2").Page);
    }
}
