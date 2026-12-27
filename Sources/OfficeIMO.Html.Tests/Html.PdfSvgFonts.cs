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
    public void ArabicSvgTextLeavesTheReadingOrderToTheReader() {
        const string text = "\u0645\u0644\u0643";
        var options = new HtmlPdfExportOptions { PdfOptions = { CompressContentStreams = false } };
        string font = Convert.ToBase64String(ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(0x0643, 0x0644, 0x0645, 0xFEE3, 0xFEE0, 0xFEDA));

        byte[] bytes = HtmlConversionDocument.Parse("<svg xmlns='http://www.w3.org/2000/svg' width='200' height='40'>"
            + "<style>@font-face{font-family:Arabic;src:url(data:font/ttf;base64," + font + ")}</style>"
            + "<text x='8' y='26' font-size='20' font-family='Arabic'>" + text + "</text></svg>")
            .ToPdf(options).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        // Common readers turn right-to-left replacement text around once more, so none may hold several letters.
        string content = System.Text.Encoding.ASCII.GetString(bytes);
        Assert.DoesNotMatch("/ActualText <FEFF06[0-9A-F]{2}06", content);
        Assert.Contains(text, PdfCore.PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<svg xmlns='http://www.w3.org/2000/svg' width='200' height='40'>", "</svg>")]
    [InlineData("<img src=\"data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' width='200' height='40'>", "</svg>\">")]
    public void FilteredSvgTextStaysSearchable(string start, string end) {
        string html = "<p>Before</p>" + start + "<filter id='f'><feColorMatrix type='hueRotate' values='90'/></filter>"
            + "<g filter='url(%23f)'><text x='8' y='26' font-size='20'>Searchable <tspan fill='red'>label</tspan></text></g>" + end;

        byte[] bytes = HtmlConversionDocument.Parse(start.StartsWith("<svg", StringComparison.Ordinal) ? html.Replace("%23", "#") : html).ToPdf().ToBytes();

        Assert.Single(PdfCore.PdfImageExtractor.ExtractImages(bytes));
        string text = PdfCore.PdfReadDocument.Open(bytes).ExtractText();
        Assert.Contains("Searchable", text, StringComparison.Ordinal);
        Assert.Contains("label", text, StringComparison.Ordinal);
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
            + "<svg width='400' height='40'>" + svgText + "</svg>";

        byte[] bytes = HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions()).ToBytes();

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        double[] widths = pdf.GetPage(1).GetWords().Where(word => word.Text == "Hamburg")
            .OrderByDescending(word => word.BoundingBox.Bottom)
            .Select(word => Math.Round(word.Letters.Sum(letter => letter.Width), 1)).ToArray();
        Assert.Equal(3, widths.Length);
        Assert.True(widths[1] > widths[0]);
        Assert.Equal(widths[1], widths[2]);
    }
}
