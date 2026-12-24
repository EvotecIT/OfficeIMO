using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_HighlightFillsTheHeightOfItsLine() {
        UglyToad.PdfPig.Core.PdfRectangle Highlight(string size, string beside) {
            using WordDocument document = LoadReviewMarkupDocument("<w:p><w:r><w:rPr><w:highlight w:val=\"yellow\"/><w:sz w:val=\"" + size + "\"/></w:rPr><w:t>Marked</w:t></w:r>" +
                "<w:r><w:rPr><w:sz w:val=\"" + beside + "\"/></w:rPr><w:t>beside</w:t></w:r></w:p>");
            using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
            return pdf.GetPage(1).Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle()).First(box => box is { Height: > 5D })!.Value;
        }

        var small = Highlight("20", "60");
        var large = Highlight("60", "20");
        Assert.Equal(large.Height, small.Height, 0.01D);
        Assert.Equal(large.Top, small.Top, 0.01D);
        Assert.Equal(72D, small.Left, 0.01D);
    }
}
