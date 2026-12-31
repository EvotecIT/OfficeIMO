using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Headers and footers that take too much of the page.
public sealed partial class WordPdfWordLayoutTests {
    private static string TallStory(int lines) => string.Concat(Enumerable.Range(1, lines).Select(line => Line(Exact20, "H" + line)));

    // Up to 80% of the page a header stays whole. A taller one shows 40% of the page, and the text stays where the whole
    // header leaves it. Where that is past the page, the text starts below the lines that show.
    [Theory]
    [InlineData(32, 32, 32)]
    [InlineData(34, 16, 34)]
    [InlineData(80, 16, 16)]
    public void SaveAsPdf_TallHeaderIsCutAndLeavesTheTextInPlace(int lines, int shown, int above) {
        using WordDocument document = Load(Line(Exact20, "BODY"), TallStory(lines));
        using PdfPigDocument pdf = Export(document);
        string[] words = pdf.GetPage(1).GetWords().Select(word => word.Text).ToArray();
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Equal(shown, words.Count(word => word.StartsWith("H", StringComparison.Ordinal)));
        Assert.Equal(above * 20D, Baseline(pdf, "H1") - Baseline(pdf, "BODY"), 0.1D);
    }

    // A single row or picture can be taller than that. Its upper part shows above the text.
    [Fact]
    public void SaveAsPdf_TallHeaderRowIsCutAboveTheText() {
        using PdfPigDocument pdf = Render(Line(Exact20, "BODY"), Table(200D, Row(Cell(200D, TallStory(60)))) + "<w:p/>");
        Assert.Equal(1, pdf.NumberOfPages);
        double body = Baseline(pdf, "BODY");
        double[] lines = pdf.GetPage(1).GetWords().Where(word => word.Text.StartsWith("H", StringComparison.Ordinal)).Select(word => word.BoundingBox.Bottom).ToArray();
        Assert.InRange(lines.Length, 14, 16);
        Assert.InRange(lines.Min() - body, 10D, 45D);
    }

    [Fact]
    public void SaveAsPdf_TallHeaderPictureIsCutAboveTheText() {
        byte[] bytes = RenderBytes(Line(Exact20, "BODY"), Paragraph(null, 240, InlinePicture(0D).Replace($"cy=\"{Emus(BoxHeight)}\"", $"cy=\"{Emus(900D)}\"")));
        PdfImagePlacement picture = Assert.Single(PdfImageExtractor.ExtractImagePlacements(bytes));
        Assert.Equal(900D, picture.Height, 1);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.InRange(PageHeight - picture.Clip!.Y - picture.Clip.Height - Baseline(pdf, "BODY"), 10D, 20D);
    }

    // Nothing can follow on a later page, so keep rules do not apply to the part that shows.
    [Fact]
    public void SaveAsPdf_TallHeaderIsCutInsideContentThatKeepsTogether() {
        string rows = string.Concat(Enumerable.Range(1, 60).Select(row => Row(Cell(200D, Line(Exact20, "H" + row)))));
        using WordDocument document = Load(Line(Exact20, "BODY"), Table(200D, rows) + "<w:p/>");
        using PdfPigDocument pdf = Export(document, new PdfCreateOptions { DefaultTableStyle = new PdfTableStyle { KeepTogether = true } });
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.InRange(pdf.GetPage(1).GetWords().Count(word => word.Text.StartsWith("H", StringComparison.Ordinal)), 14, 16);
        Assert.InRange(Baseline(pdf, "BODY"), 1D, Baseline(pdf, "H14") - 15D);
    }

    // A row that has to stay whole is clipped where the header ends, with the rows above it in place.
    [Theory]
    [InlineData("<w:trPr><w:cantSplit/></w:trPr>", null)]
    [InlineData("<w:trPr><w:trHeight w:val=\"16000\" w:hRule=\"exact\"/></w:trPr>", null)]
    [InlineData("<w:trPr><w:trHeight w:val=\"16000\" w:hRule=\"exact\"/></w:trPr>", "<w:textDirection w:val=\"tbRl\"/>")]
    [InlineData("<w:trPr><w:cantSplit/><w:trHeight w:val=\"16000\"/></w:trPr>", "<w:textDirection w:val=\"tbRl\"/>")]
    public void SaveAsPdf_TallHeaderRowThatCannotSplitIsClippedAboveTheText(string row, string? cell) {
        string tall = "<w:tr>" + row + Cell(200D, TallStory(cell != null ? 8 : row.Contains("exact", StringComparison.Ordinal) ? 30 : 60), cell) + "</w:tr>";
        using WordDocument document = Load(Line(Exact20, "BODY"), Table(200D, Row(Cell(200D, Line(Exact20, "FIRST"))) + tall) + "<w:p/>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.InRange(Baseline(pdf, "FIRST") - Baseline(pdf, "BODY"), PageHeight * 0.4D - 30D, PageHeight * 0.4D + 30D);
        Assert.Contains(pdf.GetPage(1).Letters, letter => letter.Value == "H");
    }

    // One of these lines would fit whole, but not both.
    [Fact]
    public void SaveAsPdf_TallHeaderAndFooterLinesLeaveTheTextItsRoom() {
        string tall = Line("<w:spacing w:before=\"0\" w:after=\"0\"/>", null, "<w:rPr><w:sz w:val=\"900\"/></w:rPr><w:t>I</w:t>");
        using WordDocument document = Load(Line(Exact20, "BODY"), tall, tall);
        using PdfPigDocument pdf = Export(document);
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.InRange(Baseline(pdf, "BODY"), PageHeight * 0.4D + 20D, PageHeight * 0.6D - 20D);
    }
}
