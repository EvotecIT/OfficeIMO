using OfficeIMO.Invoicing;
using OfficeIMO.Invoicing.Tests;
using OfficeIMO.Pdf;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Invoicing.Pdf.Tests;

public class PdfInvoiceLocalizationTests {
    [Fact]
    public void BuiltInLanguagePacksCoverEveryGeneratedLabel() {
        foreach (string culture in new[] { "en-US", "de-DE", "pl-PL", "fr-FR", "es-ES", "it-IT", "nl-NL", "pt-PT", "cs-CZ", "sk-SK" }) {
            InvoicePdfLanguagePack pack = InvoicePdfLanguagePack.ForCulture(culture);
            foreach (InvoicePdfText text in Enum.GetValues(typeof(InvoicePdfText)))
                Assert.False(string.IsNullOrWhiteSpace(pack[text]));
        }
    }

    [Theory]
    [InlineData("es-MX", "Factura", "Importe pendiente")]
    [InlineData("it-CH", "Fattura", "Importo dovuto")]
    [InlineData("nl-BE", "Factuur", "Te betalen")]
    [InlineData("pt-BR", "Fatura", "Montante a pagar")]
    [InlineData("cs-CZ", "Faktura", "Částka k úhradě")]
    [InlineData("sk-SK", "Faktúra", "Suma na úhradu")]
    public void AddedBuiltInLanguagesSelectByLanguageAndExposeTranslatedCoreLabels(
        string culture, string invoice, string amountDue) {
        InvoicePdfLanguagePack pack = InvoicePdfLanguagePack.ForCulture(culture);

        Assert.Equal(invoice, pack[InvoicePdfText.Invoice]);
        Assert.Equal(amountDue, pack[InvoicePdfText.AmountDue]);
    }

    [Theory]
    [InlineData("es-ES", "Factura INV-2026-001", "Importe pendiente")]
    [InlineData("it-IT", "Fattura INV-2026-001", "Importo dovuto")]
    [InlineData("nl-NL", "Factuur INV-2026-001", "Te betalen")]
    [InlineData("pt-PT", "Fatura INV-2026-001", "Montante a pagar")]
    [InlineData("cs-CZ", "Faktura INV-2026-001", "Částka k úhradě")]
    [InlineData("sk-SK", "Faktúra INV-2026-001", "Suma na úhradu")]
    public void AddedBuiltInLanguagesRenderLocalizedInvoiceLabels(
        string culture, string heading, string amountDue) {
        InvoicePdfLayoutOptions layout = InvoicePdfLayoutOptions.ForCultures(culture);

        byte[] pdf = PdfInvoiceDocument.Create(InvoiceFixture.Create(), Contract(), layout)
            .ToPdf(new InvoicePdfExportOptions { PdfOptions = MultilingualOptions(), EmbedInvoiceXml = false }).ToBytes();
        string text = PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractUnwrappedText();

        Assert.Contains(heading, text, StringComparison.Ordinal);
        Assert.Contains(amountDue, text, StringComparison.Ordinal);
    }

    [Fact]
    public void ExportCultureFormatsAmountsAndDatesWithoutChangingTheLayoutOptions() {
        Invoice invoice = InvoiceFixture.Create();
        invoice.IssueDate = new DateTime(2026, 7, 18);
        invoice.Lines[0].UnitPrice = 1234.56m;
        var layout = new InvoicePdfLayoutOptions();
        PdfInvoiceDocument document = PdfInvoiceDocument.Create(invoice, Contract(), layout);
        var german = System.Globalization.CultureInfo.GetCultureInfo("de-DE");
        byte[] xml = document.ToXmlBytes();

        string localized = Text(german);
        string invariant = Text(null);

        Assert.Contains("18.07.2026", localized, StringComparison.Ordinal);
        Assert.Contains("1.234,56", localized, StringComparison.Ordinal);
        Assert.Contains("2026-07-18", invariant, StringComparison.Ordinal);
        Assert.Contains("1,234.56", invariant, StringComparison.Ordinal);
        Assert.Equal(System.Globalization.CultureInfo.InvariantCulture, layout.FormattingCulture);
        Assert.Equal("yyyy-MM-dd", layout.DateFormat);
        Assert.Equal(xml, document.ToXmlBytes());

        string Text(System.Globalization.CultureInfo? culture) => PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf(new InvoicePdfExportOptions {
            PdfOptions = MultilingualOptions(), EmbedInvoiceXml = false, Culture = culture
        }).ToBytes())).ExtractUnwrappedText();
    }

    [Fact]
    public void MultilingualLongMixedScriptLayoutPreservesExactXmlAndVisibleMeaning() {
        Invoice invoice = InvoiceFixture.Create();
        const string mixed = "Usługa wielojęzyczna — 日本語 — العربية — हिन्दी";
        invoice.Lines[0].Name = mixed;
        invoice.Lines[0].Description = string.Join(" ", Enumerable.Repeat(mixed, 45)) + " FINAL-MIXED-SCRIPT-MARKER";
        invoice.Lines[0].UnitPrice = 1234.56m;

        InvoicePdfLayoutOptions layout = InvoicePdfLayoutOptions.ForCultures("pl-PL", "en-GB");
        PdfInvoiceDocument snapshot = PdfInvoiceDocument.Create(invoice, Contract(), layout);
        byte[] xml = snapshot.ToXmlBytes();

        layout.Languages.Clear();
        layout.DateFormat = "yyyy";
        byte[] pdf = snapshot.ToPdf(new InvoicePdfExportOptions { PdfOptions = MultilingualOptions() }).ToBytes();

        PdfDocument loaded = PdfDocument.Load(new System.IO.MemoryStream(pdf));
        Assert.Equal(xml, Assert.Single(loaded.Attachments.Extract()).Bytes);
        InvoiceReadResult embedded = InvoiceParser.Read(xml);
        Assert.Equal(invoice.Lines[0].Name, embedded.Invoice.Lines[0].Name);
        Assert.Equal(invoice.Lines[0].Description, embedded.Invoice.Lines[0].Description);

        PdfDocument visible = PdfDocument.Load(new System.IO.MemoryStream(pdf));
        string text = visible.ExtractUnwrappedText();
        Assert.True(visible.Pages.Count > 1);
        Assert.Contains("Faktura / Invoice " + invoice.Number, text, StringComparison.Ordinal);
        Assert.Contains("Sprzedawca / Seller", text, StringComparison.Ordinal);
        // Polish groups thousands with a (narrow) no-break space.
        Assert.Matches(@"1[\s\u00A0\u202F]234,56", text);
        Assert.Contains("Usługa wielojęzyczna", text, StringComparison.Ordinal);
        Assert.Contains("日本語", text, StringComparison.Ordinal);
        Assert.Contains("العربية", text, StringComparison.Ordinal);
        Assert.Contains("हिन्दी", text, StringComparison.Ordinal);
        Assert.Contains("FINAL-MIXED-SCRIPT-MARKER", text, StringComparison.Ordinal);
        Assert.True(loaded.Diagnostics().EmbeddedFontCount >= 4);

        WriteEvidence("multilingual-mixed-script", pdf, xml);
    }

    [Fact]
    public void CustomLanguagePackOverridesOwnedLabelsAndFallsBackForTheRest() {
        InvoicePdfLanguagePack custom = InvoicePdfLanguagePack.Create("sv-SE",
            new Dictionary<InvoicePdfText, string> { [InvoicePdfText.Invoice] = "Faktura" });
        var layout = new InvoicePdfLayoutOptions();
        layout.Languages.Clear();
        layout.Languages.Add(custom);
        layout.FormattingCulture = custom.Culture;

        byte[] pdf = PdfInvoiceDocument.Create(InvoiceFixture.Create(), Contract(), layout).ToPdf(new InvoicePdfExportOptions { PdfOptions = MultilingualOptions() }).ToBytes();
        string text = PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractUnwrappedText();
        Assert.Contains("Faktura INV-2026-001", text, StringComparison.Ordinal);
        Assert.Contains("Seller", text, StringComparison.Ordinal);
    }

    [Fact]
    public void PartialCustomPackUsesEnglishForEveryOmittedLabelEvenWithABuiltInCulture() {
        var custom = InvoicePdfLanguagePack.Create("pl-PL", new Dictionary<InvoicePdfText, string> { [InvoicePdfText.Invoice] = "Custom invoice" });
        var withCodes = custom.WithCodeDescriptions(units: new Dictionary<string, string> { ["XBX"] = "box" });
        var english = InvoicePdfLanguagePack.ForCulture("en-GB");
        foreach (InvoicePdfText label in Enum.GetValues(typeof(InvoicePdfText))) {
            string expected = label == InvoicePdfText.Invoice ? "Custom invoice" : english[label];
            Assert.Equal(expected, custom[label]);
            Assert.Equal(expected, withCodes[label]);
        }
        Assert.Equal("Faktura korygująca", InvoicePdfLanguagePack.ForCulture("pl-PL")[InvoicePdfText.CorrectedInvoice]);
    }

    private static PdfCreateOptions MultilingualOptions() {
        string fontPath = PdfComplianceTestFonts.FindBundledOpenTypeCffFont()!;
        Assert.NotNull(fontPath);
        byte[] baseFont = File.ReadAllBytes(fontPath);
        return new PdfCreateOptions { IncludeStandardFontToUnicodeMaps = true }
            .EmbedStandardFont(PdfStandardFont.Helvetica, baseFont, "OfficeIMO Source Serif")
            .EmbedStandardFont(PdfStandardFont.HelveticaBold, baseFont, "OfficeIMO Source Serif")
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
                new PdfEmbeddedFontFallbackCandidate("Noto Sans Japanese", File.ReadAllBytes(Asset("Website", "Apps", "OfficeIMO.Web.Converter", "Assets", "Fonts", "NotoSansJP-OfficeIMO-Common.ttf"))),
                new PdfEmbeddedFontFallbackCandidate("Noto Sans Arabic", File.ReadAllBytes(Asset("Website", "Apps", "OfficeIMO.Web.Converter", "Assets", "Fonts", "NotoSansArabic-Regular.ttf"))),
                new PdfEmbeddedFontFallbackCandidate("Noto Sans Devanagari", File.ReadAllBytes(Asset("Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "NotoSansDevanagari-Regular.ttf")))
            }));
    }

    private static string Asset(params string[] parts) =>
        Path.Combine(new[] { OfficeIMO.Tests.RepositoryTestPaths.Find() }.Concat(parts).ToArray());

    private static void WriteEvidence(string name, byte[] pdf, byte[] xml) {
        string? output = Environment.GetEnvironmentVariable("OFFICEIMO_INVOICE_PDF_EVIDENCE");
        if (string.IsNullOrWhiteSpace(output)) return;
        Directory.CreateDirectory(output!);
        File.WriteAllBytes(Path.Combine(output!, name + ".pdf"), pdf);
        File.WriteAllBytes(Path.Combine(output!, name + ".xml"), xml);
    }

    private static InvoiceXmlOptions Contract() => new() { Release = InvoiceSpecificationRelease.FacturX_1_09_2_Zugferd_2_5_2, Syntax = InvoiceSyntax.Cii, Profile = InvoiceProfile.En16931 };
}
