using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>
/// Saving remembers text that a font has already passed the loss check for. A server often reuses one options instance
/// for thousands of documents, so that memory must stay with each document and stay bounded.
/// </summary>
public sealed class PdfCleanTextDiagnosticsReuseTests {
    [Fact]
    public void ReusedOptionsRememberNoTextAcrossDocuments() {
        PdfCreateOptions options = CreateEmbeddedFontOptions();

        for (int index = 0; index < 200; index++) {
            using PdfDocument document = PdfDocument.Create(options)
                .Paragraph(p => p.AddText($"Invoice é{index:D5} for customer {index * 7:D6}, due on day {index % 28 + 1}."));
            byte[] pdf = document.ToBytes();

            Assert.NotEmpty(pdf);
            Assert.True(document.Options.CleanDiagnosedTextCount > 0);
        }

        Assert.Equal(0, options.CleanDiagnosedTextCount);
    }

    [Fact]
    public void TextWithAMissingGlyphIsRejectedAfterManyCleanDocuments() {
        PdfCreateOptions options = CreateEmbeddedFontOptions();
        for (int index = 0; index < 50; index++) {
            using PdfDocument clean = PdfDocument.Create(options).Paragraph(p => p.AddText($"Order {index} shipped"));
            clean.ToBytes();
        }

        using PdfDocument lossy = PdfDocument.Create(options).Paragraph(p => p.AddText("Order 50 shipped 中"));

        Assert.ThrowsAny<Exception>(() => lossy.ToBytes());
    }

    [Fact]
    public void RememberedTextStaysWithinItsEntryAndCharacterBounds() {
        PdfCreateOptions options = new();
        object font = new();

        for (int index = 0; index < 20_000; index++) {
            options.RecordCleanDiagnosedText("w" + index, font, null, global::OfficeIMO.Drawing.OfficeTextDirection.Auto, false, true);
        }
        Assert.InRange(options.CleanDiagnosedTextCount, 1, 8192);

        string padding = new('x', 1000);
        for (int index = 0; index < 1000; index++) {
            options.RecordCleanDiagnosedText(index.ToString("D6") + padding, font, null, global::OfficeIMO.Drawing.OfficeTextDirection.Auto, false, true);
        }
        Assert.InRange(options.CleanDiagnosedTextCount * 1006, 1006, 262_144);

        string longText = new('y', 5000);
        options.RecordCleanDiagnosedText(longText, font, null, global::OfficeIMO.Drawing.OfficeTextDirection.Auto, false, true);
        Assert.False(options.IsCleanDiagnosedText(longText, font, null, global::OfficeIMO.Drawing.OfficeTextDirection.Auto, false, true));
    }

    private static PdfCreateOptions CreateEmbeddedFontOptions() {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "Carlito-Regular.ttf"));
        return new PdfCreateOptions().EmbedStandardFont(PdfStandardFont.Helvetica, font, "Reuse probe");
    }
}
