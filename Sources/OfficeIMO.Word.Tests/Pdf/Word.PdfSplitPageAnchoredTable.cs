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
}
