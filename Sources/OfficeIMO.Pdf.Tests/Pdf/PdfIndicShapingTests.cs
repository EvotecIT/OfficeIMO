using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfIndicShapingTests {
    [Fact]
    public void DefaultPdfShapingExtractsEachIndicParagraphInLogicalOrder() {
        (string Script, string Text)[] samples = {
            ("Bengali", "বাংলা র্ক্ষি শ্রদ্ধা ক্রীড়া যুক্তাক্ষর"),
            ("Gurmukhi", "ਪੰਜਾਬੀ ਗੁਰਮੁਖੀ ਸਿੱਖ ਸ਼ਬਦ ਕ੍ਰਿਪਾ"),
            ("Gujarati", "ગુજરાતી શ્રદ્ધા પ્રાર્થના કૃષ્ણ"),
            ("Oriya", "ଓଡ଼ିଆ ଶ୍ରଦ୍ଧା ପ୍ରାର୍ଥନା କ୍ଷେତ୍ର"),
            ("Tamil", "தமிழ் கௌரி கொண்டாட்டம் ஸ்ரீ"),
            ("Telugu", "తెలుగు కృష్ణ ప్రార్థన దృష్టి"),
            ("Kannada", "ಕನ್ನಡ ಕೃಷ್ಣ ಪ್ರಾರ್ಥನೆ ದೃಷ್ಟಿ"),
            ("Malayalam", "മലയാളം ക്ഷമ ശ്രീ പ്രാർത്ഥന കേരളം")
        };
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests");
        string assets = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "Indic");
        foreach (var (script, _) in samples) {
            byte[] data = File.ReadAllBytes(Path.Combine(assets, "NotoSans" + script + "-Regular.ttf"));
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(script, data));
        }
        var document = PdfDocument.Create(options);
        foreach ((string script, string text) in samples) document.AddParagraph().AddText(text).FontFamily(script);

        byte[] bytes = document.ToBytes();
        string[] extracted = PdfDocument.Load(bytes).ExtractText().Split(new[] { '\r', '\n' },
            StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim()).ToArray();

        Assert.Equal(samples.Select(sample => sample.Text), extracted);
        Assert.False(report.HasLoss);
    }
}
