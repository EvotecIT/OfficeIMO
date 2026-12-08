using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_DrawsNoUnderlineForAnUnderlineElementWithoutAValue() {
        const string body =
            "<w:p><w:r><w:rPr><w:u w:color=\"000000\"/></w:rPr><w:t>Plain</w:t></w:r></w:p>" +
            "<w:p><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t>Lined</w:t></w:r></w:p>";
        using var document = LoadReviewMarkupDocument(body);

        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Final);
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToList();
        var paths = page.Paths.Select(path => path.GetBoundingRectangle()).Where(bounds => bounds.HasValue)
            .Select(bounds => bounds!.Value).ToList();
        bool Underlined(string text) {
            var box = Assert.Single(words, word => word.Text == text).BoundingBox;
            return paths.Any(line => line.Left < box.Right && line.Right > box.Left &&
                line.Top <= box.Bottom + 1D && line.Top > box.Bottom - 6D);
        }

        Assert.False(Underlined("Plain"));
        Assert.True(Underlined("Lined"));
    }
}
