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
}
