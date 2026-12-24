using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordLiteralLineSeparatorPdfTests {
    [Fact]
    public void LiteralLineSeparatorIsABlankCharacterThatStaysOnTheLine() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Before\u2028After");
        PdfReadDocument pdf = PdfReadDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        string text = Assert.Single(pdf.Pages).ExtractText();
        Assert.DoesNotContain('\u2028', text);
        Assert.Contains("Before After", text);
    }
}
