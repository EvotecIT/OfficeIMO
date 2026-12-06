using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfDevanagariShapingTests {
    [Fact]
    public void DefaultPdfShapingPaintsDevanagariAndExtractsTheLogicalText() {
        const string family = "Noto Sans Devanagari";
        const string source = "देवनागरी। हिन्दी पुस्तक धर्म क्षेत्र र्क्षि १२३";
        byte[] font = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources",
            "OfficeIMO.Drawing.Tests", "TestAssets", "NotoSansDevanagari-Regular.ttf"));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions { CompressContentStreams = false }
            .ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests")
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, font))
            .Language("hi");

        var document = PdfDocument.Create(options);
        document.AddParagraph().AddText(source).FontFamily(family);
        byte[] bytes = document.ToBytes();

        Assert.Equal(source, PdfDocument.Load(bytes).ExtractText().Trim());
        Assert.False(report.HasLoss);
        Assert.Contains("/ActualText", Encoding.ASCII.GetString(bytes), StringComparison.Ordinal);
    }
}
