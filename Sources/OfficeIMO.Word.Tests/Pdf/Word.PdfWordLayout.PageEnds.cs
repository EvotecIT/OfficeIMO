using UglyToad.PdfPig.Content;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Content that reaches the end of a page. The text area runs from 36 to 805.9 points below the page's top.
public sealed partial class WordPdfWordLayoutTests {
    private static string Exact(string text, double height, string properties = "", string content = "") =>
        $"<w:p><w:pPr>{properties}<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"{Twips(height)}\" w:lineRule=\"exact\"/></w:pPr>{content}<w:r><w:t>{text}</w:t></w:r></w:p>";

    private static double Below(Page page, string text) =>
        page.Height - Assert.Single(page.GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;

    // A heading is a paragraph: without "keep lines together" it splits at the page end, two lines on each side at least.
    [Fact]
    public void SaveAsPdf_HeadingWithoutKeepLinesSplitsBetweenPages() {
        string lines = string.Concat(Enumerable.Range(1, 3).Select(line => $"<w:r><w:t>H{line}</w:t><w:br/></w:r>"));
        // The filler leaves room for three of the heading's four lines.
        using PdfPigDocument pdf = Render(Exact("FILLER", 700D) +
            Exact("H4", 20D, "<w:pStyle w:val=\"Heading1\"/><w:keepNext w:val=\"0\"/><w:keepLines w:val=\"0\"/>", lines));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(new[] { "FILLER", "H1", "H2" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
        Assert.Equal(new[] { "H3", "H4" }, pdf.GetPage(2).GetWords().Select(word => word.Text));
    }

    // Text keeps clear of the height a resizing box needs for its text, not of the height stored before its text grew.
    [Fact]
    public void SaveAsPdf_TextStartsBelowAWrappedBoxFittedToItsText() {
        string content = string.Concat(Enumerable.Range(1, 8).Select(line => Exact("L" + line, 20D)));
        string box = AnchoredShape(1, 0, 40D, "339382", content, "t").Replace("<a:noAutofit/>", "<a:spAutoFit/>")
            .Replace("<wp:wrapNone/>", "<wp:wrapTopAndBottom/>");
        using PdfPigDocument pdf = Render(Exact("FIRST", 20D, content: $"<w:r>{box}</w:r>") +
            string.Concat(Enumerable.Range(1, 8).Select(line => Exact("B" + line, 20D))));
        Page page = pdf.GetPage(1);
        // The box starts at 150 points and holds 160 points of text between its insets of 3.6 points.
        Assert.InRange(Below(page, "L8"), 290D, 315D);
        Assert.True(Below(page, "B4") < 150D);
        Assert.All(Enumerable.Range(1, 8).Select(line => Below(page, "B" + line)), y => Assert.True(y < 150D || y > 317D, $"Text at {y} is on the box."));
        Assert.True(Below(page, "B8") > 317D);
    }

    // A style can move its paragraphs into the margins.
    [Fact]
    public void SaveAsPdf_StyleWithNegativeIndentsReachesIntoTheMargins() {
        using PdfPigDocument pdf = Render(Exact("OUT", 20D, "<w:pStyle w:val=\"Wide\"/>") + Exact("IN", 20D),
            styles: "<w:style w:type=\"paragraph\" w:styleId=\"Wide\"><w:name w:val=\"Wide\"/><w:pPr><w:ind w:left=\"-200\"/></w:pPr></w:style>");
        double Left(string text) => pdf.GetPage(1).GetWords().Single(word => word.Text == text).Letters[0].StartBaseLine.X;
        Assert.Equal(10D, Left("IN") - Left("OUT"), 0.1D);
    }
}
