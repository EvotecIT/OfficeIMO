using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfMathAlphanumericFallbackTests {
    [Fact]
    public void MathematicalLettersNoFontCoversAreWrittenAsStyledBaseLetters() {
        using PdfDocument document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = false, CompressContentStreams = false });
        document.Paragraph(paragraph => paragraph.AddText("\U0001D44E + \U0001D41B = \U0001D7D0"));

        byte[] bytes = document.ToBytes();

        Assert.Equal("a + b = 2", PdfReadDocument.Open(bytes).ExtractText().Trim());
        string raw = System.Text.Encoding.ASCII.GetString(bytes);
        Assert.Contains("/Helvetica-Oblique", raw);
        Assert.Contains("/Helvetica-Bold", raw);
    }

    [Fact]
    public void MathematicalLettersAFontCoversAreKept() {
        var fallbacks = new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Math letters", ManagedTextShapingTestAssets.CreateFont(0x1D44E))
        });
        using PdfDocument document = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = false }.RegisterEmbeddedFontFallbacks(fallbacks));
        document.Paragraph(paragraph => paragraph.AddText("\U0001D44E \U0001D41B"));

        Assert.Equal("\U0001D44E b", PdfReadDocument.Open(document.ToBytes()).ExtractText().Trim());
    }
}
