using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A page-anchored table too tall for its page moves up until the rows that start there end at the bottom
    // margin, and goes on from the top margin of the next page. Before Word 2013 layout, it keeps its place and its
    // rows run on to the page edge.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 48D)]
    [InlineData(WordCompatibilityMode.Word2010, 78D)]
    public void SaveAsPdf_PageAnchoredTableThatSplitsEndsAtTheBottomMarginInModernLayout(WordCompatibilityMode mode, double rise) {
        string rows = string.Concat(Enumerable.Range(1, 8).Select(row =>
            "<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"2000\" w:hRule=\"exact\"/></w:trPr><w:tc><w:p><w:r><w:t>ROW" + row + "</w:t></w:r></w:p></w:tc></w:tr>"));
        using WordDocument document = LoadReviewMarkupDocument(
            "<w:tbl><w:tblPr><w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"3000\"/><w:tblW w:w=\"9360\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"9360\"/></w:tblGrid>" + rows + "</w:tbl><w:p/>");
        document.CompatibilitySettings.CompatibilityMode = mode;

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        List<(string Text, double Y)> Rows(int page) => pdf.GetPage(page).GetWords().Select(word => (word.Text, word.Letters[0].StartBaseLine.Y)).ToList();
        // Six rows of 100 points placed at 150 would end at 750, so they move up by 30 to end at the margin, 720.
        var first = Rows(1);
        var second = Rows(2);
        Assert.Equal(new[] { "ROW1", "ROW2", "ROW3", "ROW4", "ROW5", "ROW6" }, first.Select(row => row.Text));
        Assert.Equal(new[] { "ROW7", "ROW8" }, second.Select(row => row.Text));
        Assert.Equal(rise, second[0].Y - first[0].Y, 0);
    }
}
