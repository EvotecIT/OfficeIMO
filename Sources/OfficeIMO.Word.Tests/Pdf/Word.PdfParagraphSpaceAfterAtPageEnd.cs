using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:t>End</w:t></w:r>")]
    public void SaveAsPdf_LastParagraphFitsWhenOnlyItsSpaceAfterPassesTheBottomMargin(string content) {
        // 30 lines of 21 pt leave 18 pt of the 648 pt body: room for an 11 pt Calibri line at 1.15 spacing,
        // not for the 10 pt after it. Word lets space after run past the bottom margin.
        string body = string.Concat(Enumerable.Repeat(
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"420\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>Line</w:t></w:r></w:p>", 30)) +
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"200\" w:line=\"276\" w:lineRule=\"auto\"/><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"/><w:sz w:val=\"22\"/></w:rPr></w:pPr>" +
            content + "</w:p>";

        using WordDocument document = LoadReviewMarkupDocument(body);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Final);
        Assert.Equal(1, pdf.NumberOfPages);
    }
}
