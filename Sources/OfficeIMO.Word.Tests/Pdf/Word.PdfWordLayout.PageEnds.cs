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
}
