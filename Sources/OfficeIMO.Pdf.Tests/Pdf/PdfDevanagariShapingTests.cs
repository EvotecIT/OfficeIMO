using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfDevanagariShapingTests {
    [Fact]
    public void DefaultPdfShapingPaintsDevanagariAndExtractsTheLogicalText() {
        const string family = "Noto Sans Devanagari";
        const string source = "देवनागरी। हिन्दी पुस्तक धर्म क्षेत्र र्क्षि १२३";
        byte[] font = LoadFont();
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

    [Fact]
    public void DefaultPdfShapingReportsLossWhenTheFontHasNoModernDevanagariScript() {
        const string family = "Legacy Devanagari";
        byte[] font = LoadFont();
        for (int index = 0; index + 4 <= font.Length; index++) {
            if (font.AsSpan(index, 4).SequenceEqual("dev2"u8)) "zzzz"u8.CopyTo(font.AsSpan(index, 4));
        }
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report)
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(family, font));
        var document = PdfDocument.Create(options);
        document.AddParagraph().AddText("कि").FontFamily(family);

        Assert.ThrowsAny<global::OfficeIMO.OfficeConversionException>(() => document.ToBytes());
        Assert.Contains(report.Warnings, warning => warning.Code == "unsupported-complex-script-shaping");
    }

    private static byte[] LoadFont() => File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources",
        "OfficeIMO.Drawing.Tests", "TestAssets", "NotoSansDevanagari-Regular.ttf"));
}
