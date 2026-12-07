using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordLiteralLineSeparatorPdfTests {
    [Fact]
    public void LiteralLineSeparatorRendersAsALineBreakInsteadOfAGlyph() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Before\u2028After");
        PdfReadDocument pdf = PdfReadDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        string text = Assert.Single(pdf.Pages).ExtractText();
        Assert.DoesNotContain('\u2028', text);
        string[] lines = text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim()).ToArray();
        Assert.Contains("Before", lines);
        Assert.Contains("After", lines);
    }
}
