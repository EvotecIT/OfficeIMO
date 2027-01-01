using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Wrapped pictures that reach content laid out before their own paragraph, and the ends of the page.
public sealed partial class WordPdfWordLayoutTests {
    private const string WrapSquare = "<wp:wrapSquare wrapText=\"bothSides\"/>";

    private static PdfPigDocument RenderIn(WordCompatibilityMode mode, string body, string? header = null, WordPdfMarkupView view = WordPdfMarkupView.AllMarkup) {
        using WordDocument document = Load(body, header);
        document.CompatibilitySettings.CompatibilityMode = mode;
        return Export(document, markup: view);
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

    // An inserted picture in the header is drawn on its line like an underlined one, beside a page number.
    [Fact]
    public void SaveAsPdf_InsertedHeaderPictureIsDrawnInItsLine() {
        string beside = "<w:r><w:tab/></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        string picture = "<w:r>" + InlinePicture(0D) + "</w:r>";
        using PdfPigDocument plain = Render(Exact("BODY", 20D), "<w:p>" + picture.Replace("<w:r>", "<w:r><w:rPr><w:u w:val=\"single\"/></w:rPr>") + beside + "</w:p>" + Exact("AFTER", 20D));
        using PdfPigDocument pdf = Render(Exact("BODY", 20D), "<w:p><w:ins w:id=\"1\" w:author=\"A\">" + picture + "</w:ins>" + beside + "</w:p>" + Exact("AFTER", 20D));

        Assert.Equal(Assert.Single(plain.GetPage(1).GetImages()).BoundingBox.Top, Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Top, 1);
        Assert.Equal(Baseline(plain, "AFTER"), Baseline(pdf, "AFTER"), 1);
    }

    // A positional tab to the left margin ends the line of an underlined picture before it, like a line break. That line has the line spacing of the text.
    [Fact]
    public void SaveAsPdf_PictureBeforeAPositionalTabStandsOnItsOwnLine() {
        double After(string separator) {
            using PdfPigDocument pdf = Render(Exact("BODY", 20D), "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"480\" w:lineRule=\"auto\"/></w:pPr><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr>" +
                InlinePicture(0D) + "</w:r><w:r>" + separator + "</w:r><w:r><w:t>AFTER</w:t></w:r></w:p>");
            return Baseline(pdf, "AFTER");
        }
        Assert.Equal(After("<w:br/>"), After("<w:ptab w:relativeTo=\"margin\" w:alignment=\"left\" w:leader=\"none\"/>"), 1);
    }

    // The text before a positional tab stands on the picture's line, whether the tab has a run of its own or not. Up to Word 2010 the
    // picture's larger font adds nothing to a line with text. Later layouts make the line as high as that font asks for.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, 23D, 1D)]
    [InlineData(WordCompatibilityMode.Word2013, 57.3D, 2.5D)]
    public void SaveAsPdf_TextBeforeAPositionalTabStandsOnThePictureLine(WordCompatibilityMode mode, double expected, double tolerance) {
        const string Font = "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/>";
        const string Tab = "<w:ptab w:relativeTo=\"margin\" w:alignment=\"left\" w:leader=\"none\"/>", Text = "<w:r><w:rPr>" + Font + "<w:sz w:val=\"20\"/></w:rPr>";
        foreach (string tab in new[] { Tab, "</w:r>" + Text + Tab }) {
            using PdfPigDocument pdf = RenderIn(mode, "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"480\" w:lineRule=\"auto\"/></w:pPr><w:r><w:rPr>" + Font + "<w:sz w:val=\"80\"/></w:rPr>" +
                InlinePicture(0D) + "</w:r>" + Text + "<w:t>BESIDE</w:t>" + tab + "</w:r>" + Text + "<w:t>AFTER</w:t></w:r></w:p>");
            Assert.Equal(expected, Baseline(pdf, "BESIDE") - Baseline(pdf, "AFTER"), tolerance);
        }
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

    // Header tables make room for the rules along their outer edges as body tables do: 3 points above and 1 below the row.
    [Fact]
    public void SaveAsPdf_HeaderTableReservesItsOuterRules() {
        double After(string? borders) {
            using PdfPigDocument pdf = Render(Exact("BODY", 20D), Table(500D, Row(Cell(500D, Exact("CELL", 20D))), borders) + Exact("AFTER", 20D));
            return Baseline(pdf, "AFTER");
        }
        Assert.Equal(4D, After(null) - After("<w:tblBorders><w:top w:val=\"single\" w:sz=\"24\"/><w:bottom w:val=\"single\" w:sz=\"8\"/></w:tblBorders>"), 1);
    }

    // The rule under the first row ends inside the table, which leaves the header as tall as its rows and the outer rule.
    [Fact]
    public void SaveAsPdf_HeaderTableWithARuleInsideKeepsItsHeight() {
        string ruled = "<w:tcBorders><w:top w:val=\"single\" w:sz=\"8\"/><w:bottom w:val=\"single\" w:sz=\"8\"/></w:tcBorders>";
        string first = Row(Cell(500D, Exact("CELL", 20D), ruled)).Replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>");
        using PdfPigDocument pdf = Render(Exact("BODY", 20D), Table(500D, first + Row(Cell(500D, Exact(string.Empty, 20D)))));
        Assert.InRange(Below(pdf.GetPage(1), "BODY") - Below(pdf.GetPage(1), "CELL"), 40D, 43D);
    }

    // The crop of the left half stands although the picture's bottom side reaches a little past the image.
    [Fact]
    public void SaveAsPdf_PictureKeepsItsCropWhenAnotherSideReachesOutside() {
        double DrawnWidth(string crop) {
            using PdfPigDocument pdf = Render(Paragraph("TEXT", 240, InlinePicture(0D).Replace("<a:stretch>", crop + "<a:stretch>")));
            return Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Width;
        }
        Assert.Equal(DrawnWidth("<a:srcRect l=\"50000\"/>"), DrawnWidth("<a:srcRect l=\"50000\" b=\"-1000\"/>"), 1);
        Assert.NotEqual(DrawnWidth(string.Empty), DrawnWidth("<a:srcRect l=\"50000\" b=\"-1000\"/>"), 1);
    }
}
