using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.TestSupport;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlPdfSynthesizedFontStylesTests {
    [Theory]
    [InlineData("<b>sample</b>", true, false)]
    [InlineData("<i>sample</i>", false, true)]
    [InlineData("<b><i>sample</i></b>", true, true)]
    [InlineData("<a href='https://example.test'><b>sample</b></a>", true, false)]
    [InlineData("<span style='font-weight:500'>sample</span>", false, false)]
    [InlineData("<p style='font-synthesis:none'><b><i>sample</i></b></p>", false, false)]
    [InlineData("<p style='font-synthesis:style'><b><i>sample</i></b></p>", false, true)]
    [InlineData("<p style='font-synthesis-style:none'><b><i>sample</i></b></p>", true, false)]
    [InlineData("<p style='font-synthesis:none'><b style='font-synthesis-weight:auto'><i>sample</i></b></p>", true, false)]
    [InlineData("<p style='font-synthesis:none'><b style='font-synthesis:initial'>sample</b></p>", true, false)]
    [InlineData("<p style='font-synthesis:none'><b style='font-synthesis:nonsense'>sample</b></p>", false, false)]
    public void ARegularWebFontIsThickenedAndSlantedLikeInBrowsers(string html, bool bold, bool italic) {
        string pdf = Write(html, out string text, "Regular");

        Assert.Contains("sample", text);
        AssertStyle(pdf, bold, italic);
        // Every style is painted from the one program.
        Assert.Single(Regex.Matches(pdf, "/FontFile2 ").Cast<Match>());
    }

    [Theory]
    [InlineData("<b>sample</b>", "Bold", false, false)]
    [InlineData("<i>sample</i>", "Italic", false, false)]
    [InlineData("<b><i>sample</i></b>", "Italic", true, false)]
    public void AFaceOfTheFamilyIsUsedBeforeAnythingIsSynthesized(string html, string face, bool bold, bool italic) {
        string pdf = Write(html, out _, "Regular", "Bold", "Italic");

        Assert.Matches("/BaseFont /[A-Z]+\\+[^ /]*" + face + "\\b", pdf);
        AssertStyle(pdf, bold, italic);
    }

    [Fact]
    public void SynthesizedTextIsAsWideAsRegularText() {
        HtmlRenderText Measure(string html) => Assert.Single(HtmlRenderTestDriver.Render("<style>body{font:32px Fixture}</style>" + html, Options("Regular"))
            .Pages[0].Visuals.OfType<HtmlRenderText>());

        double regular = Measure("sample").TextAdvanceWidth!.Value;
        Assert.Equal(regular, Measure("<b>sample</b>").TextAdvanceWidth!.Value, 6);
        Assert.Equal(regular, Measure("<b><i>sample</i></b>").TextAdvanceWidth!.Value, 6);
    }

    [Fact]
    public void ADrawingOfThePageHonorsFontSynthesis() {
        byte[] Draw(string html) => OfficeDrawingRasterRenderer.Render(HtmlRenderTestDriver.Render(
            "<style>body{font:32px Fixture}</style>" + html, Options("Regular")).Pages[0].CreateDrawing(), scale: 1D).GetPixels();

        byte[] regular = Draw("<span>sample</span>");
        Assert.NotEqual(regular, Draw("<b>sample</b>"));
        Assert.Equal(regular, Draw("<b style='font-synthesis:none'>sample</b>"));
    }

    private static void AssertStyle(string pdf, bool bold, bool italic) {
        // 32 pixels are 24 points, thickened by a 32nd of that and slanted by a quarter of the height.
        Assert.Equal(bold, Regex.IsMatch(pdf, @"\b2 Tr\s+0?\.75 w\b"));
        Assert.Equal(bold, Regex.IsMatch(pdf, @"\b2 Tr\b"));
        Assert.Equal(italic, Regex.IsMatch(pdf, @"\b1 0 0?\.25 1 \S+ \S+ Tm\b"));
    }

    private static string Write(string html, out string text, params string[] faces) {
        var options = new HtmlPdfExportOptions(Options(faces)) { PdfOptions = new PdfCreateOptions { CompressContentStreams = false } };
        byte[] pdf = HtmlConversionDocument.Parse("<style>body{font:32px Fixture}</style>" + html).ToPdf(options).ToBytes();
        text = string.Concat(PdfReadDocument.Open(pdf).Pages.Select(page => page.ExtractText()));
        return PdfSyntaxText.Read(pdf);
    }

    private static HtmlRenderOptions Options(params string[] faces) {
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 600D };
        foreach (string face in faces) {
            OfficeFontStyle style = face == "Bold" ? OfficeFontStyle.Bold : face == "Italic" ? OfficeFontStyle.Italic : OfficeFontStyle.Regular;
            options.Fonts.Add("Fixture", File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(),
                "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-" + face + ".ttf")), OfficeFontFaceDescriptor.FromStyle(style));
        }
        return options;
    }
}
