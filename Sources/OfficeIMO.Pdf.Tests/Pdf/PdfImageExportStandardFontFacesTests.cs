using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfImageExportStandardFontFacesTests {
    [Fact]
    public void SuppliedStandardFontFacesRenderUnembeddedTextWithoutAFidelityLoss() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) return;

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = false })
            .Paragraph(paragraph => paragraph.AddText("Unembedded Helvetica"))
            .ToBytes();
        using var document = PdfDocument.Load(pdf);
        PdfImageExportOptions Strict() => new() { Policy = new OfficeImageExportPolicy { FailOnLoss = true } };
        Assert.Throws<OfficeImageExportPolicyException>(() => document.ToImages(OfficeImageExportFormat.Png, Strict()));

        var options = Strict().UseStandardFontFaces(PdfStandardFont.HelveticaBold,
            new PdfEmbeddedFontFamily("Substitute", File.ReadAllBytes(fontPath)));
        var image = Assert.Single(document.ToImages(OfficeImageExportFormat.Png, options));
        Assert.All(image.Diagnostics, diagnostic => Assert.Equal(OfficeConversionLossKind.None, diagnostic.LossKind));
    }
}
