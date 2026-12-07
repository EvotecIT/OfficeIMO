using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfKhmerMyanmarShapingTests {
    [Theory]
    [InlineData("Khmer", "សួស្តី", "កម្ពុជា")]
    [InlineData("Myanmar", "မြန်မာ", "စာ")]
    public void DefaultShapingAndCallerWordBreaksPreserveLogicalSource(string script, string first, string second) {
        string text = first + second;
        string assets = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "KhmerMyanmar");
        byte[] data = File.ReadAllBytes(Path.Combine(assets, "NotoSans" + script + "-Regular.ttf"));
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests")
            .TextLineBreaks(source => source == text ? new[] { first.Length } : Array.Empty<int>());
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(script, data));
        var document = PdfDocument.Create(options);
        document.AddParagraph().AddText(text).FontFamily(script);

        byte[] bytes = document.ToBytes();
        Assert.Equal(text, PdfDocument.Load(bytes).ExtractText().Trim());
        Assert.False(report.HasLoss);
    }
}
