using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordPdfUnsetDefaultFontTests {
    [Theory]
    [InlineData(true, "Times")]
    [InlineData(false, "Aptos")]
    public void TextWithoutAnyFontTakesTheFontWordFallsBackTo(bool hasDocumentDefaults, string expected) {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            foreach (RunFonts fonts in styles.Descendants<RunFonts>().ToList()) fonts.Remove();
            if (!hasDocumentDefaults) styles.DocDefaults!.Remove();
        });
        document.AddParagraph("Plain");
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Aptos", ManagedTextShapingTestAssets.CreateFont('P', 'l', 'a', 'i', 'n')));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Times New Roman", ManagedTextShapingTestAssets.CreateFont('P', 'l', 'a', 'i', 'n')));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains(expected, letter.FontName, StringComparison.Ordinal));
    }

    [Fact]
    public void ArabicTextWithoutDocumentDefaultsTakesArialLikeWordsBlankDocument() {
        const string text = "\u0627\u0644 \u0627\u0644";
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            foreach (RunFonts fonts in styles.Descendants<RunFonts>().ToList()) fonts.Remove();
            styles.DocDefaults!.Remove();
        });
        document.AddParagraph(text);
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        foreach (string family in new[] { "Aptos", "Times New Roman", "Arial" })
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, ManagedTextShapingTestAssets.CreateFont(' ', '\u0627', '\u0644')));
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains("Arial", letter.FontName, StringComparison.Ordinal));
    }
}
