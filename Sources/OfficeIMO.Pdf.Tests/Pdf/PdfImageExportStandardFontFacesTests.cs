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

    [Fact]
    public void StyleWithoutASuppliedFaceStaysALossPastTheDrawingFontScan() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) return;

        // Enough regular text spans to exhaust the drawing's font diagnostic scan before the bold span.
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions { EmbedDefaultFonts = false })
            .Canvas(canvas => {
                for (int index = 0; index < 300; index++) {
                    canvas.Text("r", OfficeLength.Points(20 + index % 20 * 20), OfficeLength.Points(20 + index / 20 * 10),
                        OfficeLength.Points(20), OfficeLength.Points(10), OfficeLength.Points(6));
                }
                canvas.Text("Bold", OfficeLength.Points(20), OfficeLength.Points(400), OfficeLength.Points(100),
                    OfficeLength.Points(20), OfficeLength.Points(10), font: PdfStandardFont.HelveticaBold);
            })
            .ToBytes();
        using var document = PdfDocument.Load(pdf);
        var options = new PdfImageExportOptions { Policy = new OfficeImageExportPolicy { FailOnLoss = true } }
            .UseStandardFontFaces(PdfStandardFont.Helvetica, new PdfEmbeddedFontFamily("Substitute", File.ReadAllBytes(fontPath)));

        Assert.Throws<OfficeImageExportPolicyException>(() => document.ToImages(OfficeImageExportFormat.Png, options));
    }
}
