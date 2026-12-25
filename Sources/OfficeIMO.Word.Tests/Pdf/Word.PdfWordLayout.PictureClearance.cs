using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Wrapped pictures that reach content laid out before their own paragraph, and the ends of the page.
public sealed partial class WordPdfWordLayoutTests {
    private const string WrapSquare = "<wp:wrapSquare wrapText=\"bothSides\"/>";

    private static PdfPigDocument RenderIn(WordCompatibilityMode mode, string body, string? header = null) {
        using WordDocument document = Load(body, header);
        document.CompatibilitySettings.CompatibilityMode = mode;
        return Export(document);
    }

    // The picture lies over the third row of the table before it, from 86 to 96 points. It stays there. Word 2013 layout
    // moves the whole table below it, earlier layouts the covered row and the one after it.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 96D)]
    [InlineData(WordCompatibilityMode.Word2010, 36D)]
    public void SaveAsPdf_PictureOverAnEarlierTableStaysAndMovesTheTable(WordCompatibilityMode mode, double firstRow) {
        string rows = string.Concat(Enumerable.Range(1, 4).Select(row => Row(Cell(500D, Exact("ROW" + row, 20D)))));
        using PdfPigDocument plain = RenderIn(mode, Table(500D, rows) + Exact("ANCHOR", 20D));
        using PdfPigDocument pdf = RenderIn(mode, Table(500D, rows) +
            Exact("ANCHOR", 20D, content: "<w:r>" + AnchoredPicture(523D, 10D, 0D, -30D, WrapSquare, 0) + "</w:r>"));

        var page = pdf.GetPage(1);
        Assert.Equal(86D, page.Height - Assert.Single(page.GetImages()).BoundingBox.Top, 1);
        Assert.Equal(firstRow - 36D, Baseline(plain, "ROW1") - Baseline(pdf, "ROW1"), 1);
        Assert.Equal(mode == WordCompatibilityMode.Word2013 ? 60D : 20D, Baseline(plain, "ROW3") - Baseline(pdf, "ROW3"), 1);
    }

    // The header's picture reaches from 30 to 60 points, over the header line at 20 to 40. Word 2013 layout moves the line
    // below it, earlier layouts leave headers and footers alone. The body keeps clear of the picture in both.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 40D)]
    [InlineData(WordCompatibilityMode.Word2010, 0D)]
    public void SaveAsPdf_HeaderTextAvoidsItsOwnPictureInModernLayoutOnly(WordCompatibilityMode mode, double moved) {
        string picture = "<w:r>" + AnchoredPicture(523D, 30D, 0D, -10D, WrapSquare, 0) + "</w:r>";
        using PdfPigDocument plain = RenderIn(mode, Exact("BODY", 20D), Exact("HEAD", 20D) + Exact("ANCHOR", 20D));
        using PdfPigDocument pdf = RenderIn(mode, Exact("BODY", 20D), Exact("HEAD", 20D) + Exact("ANCHOR", 20D, content: picture));

        var page = pdf.GetPage(1);
        Assert.Equal(30D, page.Height - Assert.Single(page.GetImages()).BoundingBox.Top, 1);
        Assert.Equal(moved, Baseline(plain, "HEAD") - Baseline(pdf, "HEAD"), 1);
        Assert.True(Below(page, "BODY") > 60D);
    }

    // Placed 100 points above the page's end, the 200 points tall picture moves up to the bottom margin at 805.9 points, or in
    // earlier layouts to the edge of the page at 841.9. One that no text wraps around runs off the page.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, WrapSquare, 805.9D)]
    [InlineData(WordCompatibilityMode.Word2010, WrapSquare, 841.9D)]
    [InlineData(WordCompatibilityMode.Word2013, "<wp:wrapNone/>", 941.9D)]
    public void SaveAsPdf_WrappedPictureStaysOnThePage(WordCompatibilityMode mode, string wrap, double bottom) {
        using PdfPigDocument pdf = RenderIn(mode, Exact("ANCHOR", 20D, content: "<w:r>" + AnchoredPicture(100D, 200D, 0D, 705.9D, wrap, 0) + "</w:r>"));
        var page = pdf.GetPage(1);
        Assert.Equal(bottom, page.Height - Assert.Single(page.GetImages()).BoundingBox.Bottom, 1);
    }

}
