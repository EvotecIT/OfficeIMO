using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfThaiLaoShapingTests {
    [Theory]
    [InlineData("Thai", "น้ำแล้ว", "ช้าง", "กิน", "กล้วย")]
    [InlineData("Lao", "ນ້ຳແລ້ວ", "ແມວ", "ກິນ", "ປາ")]
    public void DefaultPdfShapingPreservesSourceAndWrapsAtDictionaryBoundaries(
        string script, string marked, string first, string second, string third) {
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report, "OfficeIMO.Pdf.Tests");
        options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(115), global::OfficeIMO.OfficeLength.Points(240));
        options.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(30);
        options.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(30);
        string assets = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "ThaiLao");
        byte[] font = File.ReadAllBytes(Path.Combine(assets, "NotoSans" + script + "-Regular.ttf"));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(script, font));
        var document = PdfDocument.Create(options);
        document.AddParagraph().AddText(marked).FontFamily(script);
        document.AddParagraph().AddText(first + second + third).FontFamily(script).FontSize(global::OfficeIMO.OfficeLength.Points(18));

        byte[] bytes = document.ToBytes();
        string[] lines = PdfDocument.Load(bytes).ExtractText().Split(new[] { '\r', '\n' },
            StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim()).ToArray();

        Assert.Equal(marked, lines[0]);
        Assert.True(lines.Length >= 3);
        Assert.Equal(first + second + third, string.Concat(lines.Skip(1)));
        int[] wordBoundaries = { first.Length, first.Length + second.Length };
        int offset = 0;
        foreach (string line in lines.Skip(1).Take(lines.Length - 2)) {
            offset += line.Length;
            Assert.Contains(offset, wordBoundaries);
        }
        Assert.False(report.HasLoss);
    }

    [Theory]
    [InlineData("น้ำแมวกินปลา", "น้ำ", 76)]
    [InlineData("น-\uFE0Fน", "น-\uFE0F", 80)]
    public void EmergencyAndDelimitedPdfWrappingPreserveThaiGraphemes(string source, string firstLine, int pageWidth) {
        var options = new PdfCreateOptions();
        options.PageSetup.Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(pageWidth), global::OfficeIMO.OfficeLength.Points(600));
        options.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(30);
        options.PageSetup.Margins.Right = global::OfficeIMO.OfficeLength.Points(30);
        string assets = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests", "TestAssets", "ThaiLao");
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Thai",
            File.ReadAllBytes(Path.Combine(assets, "NotoSansThai-Regular.ttf"))));
        var document = PdfDocument.Create(options);
        document.AddParagraph().AddText(source).FontFamily("Thai").FontSize(global::OfficeIMO.OfficeLength.Points(20));
        string[] lines = PdfDocument.Load(document.ToBytes()).ExtractText().Split(new[] { '\r', '\n' },
            StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim()).ToArray();

        Assert.True(lines.Length > 1);
        Assert.Equal(firstLine, lines[0]);
        Assert.Equal(source, string.Concat(lines));
    }
}
