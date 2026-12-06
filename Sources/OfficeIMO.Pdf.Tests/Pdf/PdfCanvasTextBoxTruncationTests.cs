using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfCanvasTextBoxTruncationTests {
    [Fact]
    public void TruncatedBoxWritesOnlyTheLinesThatFitAndSkipsHiddenParagraphs() {
        // The second paragraph cannot be written with an unembedded standard font, so it fails while it fits the box.
        const string text = "Visible line\nĀā";
        Assert.Throws<PdfTextEncodingPreflightException>(() => Render(text, height: 40));

        using var document = PdfDocument.Load(Render(text, height: 14));
        string extracted = document.ExtractText();
        Assert.Contains("Visible line", extracted);
        Assert.DoesNotContain("Ā", extracted);
    }

    private static byte[] Render(string text, double height) =>
        PdfDocument.Create(new PdfCreateOptions {
            BackgroundColor = null,
            EmbedDefaultFonts = false,
            PageSetup = { Size = new PdfPageSize(OfficeLength.Points(400), OfficeLength.Points(300)) }
        }).Canvas(canvas => canvas.TextBox(new[] { new PdfTextRun(text) },
            OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(150), OfficeLength.Points(height),
            new PdfCanvasTextBoxStyle {
                Background = null,
                BorderColor = null,
                PaddingX = OfficeLength.Points(0),
                PaddingY = OfficeLength.Points(0),
                FontSize = OfficeLength.Points(10),
                TruncateWrappedLines = true
            })).ToBytes();
}
