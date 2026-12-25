using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.TestAssets;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlPdfSvgFontTests {
    private const string PolishText = "Zażółć gęślą jaźń";

    [Theory]
    [InlineData("viewBox='0 0 400 80'", "", "")]
    [InlineData("", "<svg width='400' height='80'>", "</svg>")]
    [InlineData("", "<g opacity='0.75'>", "</g>")]
    public void SvgTextRegistersExplicitUnicodeFontsInsideDrawingGroups(string rootAttributes, string beforeText, string afterText) {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(PolishText.Select(character => (int)character).Distinct().ToArray());
        var options = new HtmlPdfExportOptions {
            PdfOptions = { TextFallbacks = PdfCore.PdfTextFallbackFeatures.None, ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        options.Fonts.Add("Chart Unicode", font);
        string html = "<svg xmlns='http://www.w3.org/2000/svg' width='400' height='80' " + rootAttributes + ">"
            + beforeText + "<text x='8' y='30' font-family='Chart Unicode' font-size='20'>" + PolishText + "</text>" + afterText + "</svg>";

        byte[] bytes = (HtmlConversionDocument.Parse(html).ToPdf(options)).ToBytes();

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Contains(PolishText, pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.Contains(PolishText, PdfCore.PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void SvgUnicodeTextStillRequiresCoverageWhenHostFontsAreDisabled() {
        var options = new HtmlPdfExportOptions {
            LossPolicy = OfficeLossPolicy.Fail,
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        };
        const string html = "<svg xmlns='http://www.w3.org/2000/svg' width='200' height='60'><svg width='200' height='60'><text x='5' y='30'>ęłź</text></svg></svg>";

        HtmlConversionException failure = Assert.Throws<HtmlConversionException>(() =>
            (HtmlConversionDocument.Parse(html).ToPdf(options)).ToBytes());
        Assert.Contains(failure.Diagnostics, diagnostic => diagnostic.Code == "unsupported-text-glyph"
            && diagnostic.Severity == OfficeDiagnosticSeverity.Error
            && diagnostic.LossKind == OfficeConversionLossKind.Failure
            && diagnostic.Message.Contains("U+0119", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(850)]
    [InlineData(550)]
    public void SvgTextUsesTheSameNumericWeightFaceAsHtmlText(int weight) {
        string data = Convert.ToBase64String(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "RobotoFlex.ttf")));
        string faces = string.Concat(new[] { 400, 700, 850 }.Select(face =>
            "@font-face{font-family:Variable;src:url('data:font/ttf;base64," + data + "');font-weight:" + face + "}"));
        string svgText = "<text y='27' font-family='Variable' font-size='28' font-weight='" + weight + "'>Hamburg</text>";
        string html = "<style>" + faces + "p{font:28px Variable}</style>"
            + "<p style='font-weight:400'>Hamburg</p><p style='font-weight:" + weight + "'>Hamburg</p>"
            + "<svg width='400' height='40'>" + svgText + "</svg>"
            + "<svg width='400' height='40'><mask id='m'><rect width='400' height='40' fill='white'/></mask><g mask='url(#m)'>" + svgText + "</g></svg>";

        byte[] bytes = HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions()).ToBytes();

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        double[] widths = pdf.GetPage(1).GetWords().Where(word => word.Text == "Hamburg")
            .OrderByDescending(word => word.BoundingBox.Bottom)
            .Select(word => Math.Round(word.Letters.Sum(letter => letter.Width), 1)).ToArray();
        Assert.Equal(4, widths.Length);
        Assert.True(widths[1] > widths[0]);
        Assert.Equal(widths[1], widths[2]);
        Assert.Equal(widths[1], widths[3]);
    }
}
