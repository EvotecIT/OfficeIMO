using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfNamedFontShapingDiagnosticsTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NamedFontPreflightDefersShapingWarningsUntilTheProviderAttemptsTheRun(bool declines) {
        const string text = "ܫܠܡ";
        const string family = "Named Syriac";
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(text.Select(character => (int)character).ToArray());
        IOfficeTextShapingProvider provider = declines
            ? new DecliningProvider()
            : new ManagedTextShapingTestAssets.RecordingProvider();
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, font))
            .TextShapingProvider(provider)
            .ReportDiagnosticsTo(report);
        PdfDocument document = PdfDocument.Create(options).Page(page => page.Canvas(canvas =>
            canvas.Text(new[] { new PdfTextRun(text, fontFamily: family) }, global::OfficeIMO.OfficeLength.Points(8D), global::OfficeIMO.OfficeLength.Points(8D), global::OfficeIMO.OfficeLength.Points(100D), global::OfficeIMO.OfficeLength.Points(40D))));

        Assert.Empty(document.AnalyzeTextEncoding());
        Assert.Empty(report.Warnings);
        byte[] bytes = document.ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(text, PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
        if (declines) {
            Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-complex-script-shaping");
            Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-bidirectional-text-layout");
        } else {
            report.ThrowIfLoss();
        }
    }

    [Fact]
    public void LatinModeRetriesGsubOnlyAfterTheConfiguredProviderDeclines() {
        var font = PdfTrueTypeFontProgram.Parse(ManagedTextShapingTestAssets.CreateMixedFiFlFont(), "Mixed");
        var mode = PdfTextShapingMode.LatinLigatures;
        var options = PdfTextShapingOptions.ForRendering("Mixed", mode, new DecliningProvider());
        Assert.Equal(6, Assert.Single(font.ShapeText("fi", options).Glyphs).GlyphId);
        var declined = font.ShapeText("flfi", options);
        Assert.Equal(new[] { 5, 6 }, declined.Glyphs.Select(g => g.GlyphId));
        var accepted = font.ShapeText("flfi", PdfTextShapingOptions.ForRendering("Mixed", mode, new ManagedTextShapingTestAssets.RecordingProvider()));
        Assert.Equal(new[] { 1, 1, 1, 1 }, accepted.Glyphs.Select(g => g.GlyphId));
    }

    private sealed class DecliningProvider : IOfficeTextShapingProvider {
        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) => null;
    }
}
