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

    [Theory]
    [InlineData("ព្រះរាជាណាចក្រកម្ពុជា", "Leelawadee UI", "Khmer Sangam MN", "Khmer UI", "Noto Sans Khmer")]
    [InlineData("မြန်မာနိုင်ငံ", "Myanmar Text", "Myanmar Sangam MN", "Noto Sans Myanmar", "Padauk")]
    public void TextFallbacksChooseScriptFontsFromTheTextOfAHandBuiltDocument(string text, params string[] families) {
        // Not every system has a font for the script.
        if (!families.Any(family => PdfEmbeddedFontFamily.TryFromSystem(family, out _))) return;
        var report = new PdfConversionReport();
        var document = PdfDocument.Create(new PdfCreateOptions().ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests").TextFallbacks());
        document.AddParagraph().AddText("Name ");
        document.AddParagraph().AddText(text);

        byte[] first = document.ToBytes();
        Assert.Contains(text, PdfDocument.Load(first).ExtractText());
        Assert.False(report.HasLoss);
    }

    [Fact]
    public void ScriptTextIsStillCheckedWhenSystemFontsAreTurnedOffAfterTextFallbacks() {
        var options = new PdfCreateOptions().TextFallbacks();
        options.ResourcePolicy.AllowSystemFontEmbedding = false;
        var document = PdfDocument.Create(options);
        document.AddParagraph().AddText("ព្រះរាជាណាចក្រ");

        Assert.NotEmpty(document.AnalyzeTextEncoding());
    }
}
