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
        // No face covers both halves of the text, so it is drawn in two runs.
        HtmlRenderOptions options = Options();
        foreach (OfficeFontUnicodeRange range in new[] { new OfficeFontUnicodeRange('a', 'l'), new OfficeFontUnicodeRange('m', 'z') })
            options.Fonts.Add("Fixture", FaceData("Regular"), unicodeRanges: new OfficeFontUnicodeRangeSet(new[] { range }));
        OfficeDrawing Draw(string html) => HtmlRenderTestDriver.Render("<style>body{font:32px Fixture}</style>" + html, options).Pages[0].CreateDrawing();
        byte[] Pixels(string html) => OfficeDrawingRasterRenderer.Render(Draw(html), scale: 1D).GetPixels();

        byte[] regular = Pixels("<span>sample</span>");
        Assert.NotEqual(regular, Pixels("<b>sample</b>"));
        Assert.Equal(regular, Pixels("<b style='font-synthesis:none'>sample</b>"));
        Assert.DoesNotContain("font-synthesis", OfficeDrawingSvgExporter.ToSvg(Draw("<b>sample</b>")));
        Assert.Contains("font-synthesis:none", OfficeDrawingSvgExporter.ToSvg(Draw("<b style='font-synthesis:none'><i>sample</i></b>")));
    }

    [Theory]
    [InlineData("")]
    [InlineData("font-synthesis:none")]
    public void AnSvgKeepsTheGlyphsOfTextWithoutItsOwnBoldFace(string style) {
        HtmlRenderOptions options = Options("Regular");
        string svg = OfficeDrawingSvgExporter.ToSvg(HtmlRenderTestDriver.Render(
            "<b style='font:italic bold 32px Fixture;" + style + "'>sample</b>", options).Pages[0].CreateDrawing());

        Match embedded = Assert.Single(Regex.Matches(svg, @"url\(['""]?data:[^,]+;base64,([^)'""]+)").Cast<Match>());
        var fonts = new OfficeFontFaceCollection();
        fonts.Add("Embedded", Convert.FromBase64String(embedded.Groups[1].Value));
        Assert.True(Assert.Single(fonts.Faces).Covers("sample"));
    }

    [Theory]
    [InlineData("", true, true)]
    [InlineData("font-synthesis:none", false, false)]
    [InlineData("font-synthesis-weight:none", false, true)]
    [InlineData("font-synthesis-style:none", true, false)]
    public void AFontOfThePdfWriterHonorsFontSynthesis(string style, bool bold, bool italic) {
        var options = new HtmlPdfExportOptions { PdfOptions = new PdfCreateOptions { CompressContentStreams = false } };
        options.PdfOptions.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("WriterFixture", FaceData("Regular")));

        string pdf = PdfSyntaxText.Read(HtmlConversionDocument.Parse(
            "<b style='font:italic bold 32px WriterFixture;" + style + "'>sample</b>").ToPdf(options).ToBytes());

        Assert.Equal(bold, Regex.IsMatch(pdf, @"\b2 Tr\b"));
        Assert.Equal(italic, Regex.IsMatch(pdf, @"\b1 0 0?\.\d+ 1 \S+ \S+ Tm\b"));
    }

    [Fact]
    public void AFontProgramOfTheHostWithoutBoundedOutlinesKeepsItsRegularFace() {
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 600D };
        options.Fonts.FontProgramProvider = new PlainProgramProvider();
        options.Fonts.Add("Fixture", FaceData("Regular"));

        string pdf = Write("<b><i>sample</i></b>", options, out string text);

        Assert.Contains("sample", text);
        AssertStyle(pdf, bold: false, italic: false);
    }

    private static void AssertStyle(string pdf, bool bold, bool italic) {
        // 32 pixels are 24 points, thickened by a 32nd of that and slanted by a quarter of the height.
        Assert.Equal(bold, Regex.IsMatch(pdf, @"\b2 Tr\s+0?\.75 w\b"));
        Assert.Equal(bold, Regex.IsMatch(pdf, @"\b2 Tr\b"));
        Assert.Equal(italic, Regex.IsMatch(pdf, @"\b1 0 0?\.25 1 \S+ \S+ Tm\b"));
    }

    private static string Write(string html, out string text, params string[] faces) => Write(html, Options(faces), out text);

    private static string Write(string html, HtmlRenderOptions renderOptions, out string text) {
        var options = new HtmlPdfExportOptions(renderOptions) { PdfOptions = new PdfCreateOptions { CompressContentStreams = false } };
        byte[] pdf = HtmlConversionDocument.Parse("<style>body{font:32px Fixture}</style>" + html).ToPdf(options).ToBytes();
        text = string.Concat(PdfReadDocument.Open(pdf).Pages.Select(page => page.ExtractText()));
        return PdfSyntaxText.Read(pdf);
    }

    private static HtmlRenderOptions Options(params string[] faces) {
        var options = new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 600D };
        foreach (string face in faces) {
            OfficeFontStyle style = face == "Bold" ? OfficeFontStyle.Bold : face == "Italic" ? OfficeFontStyle.Italic : OfficeFontStyle.Regular;
            options.Fonts.Add("Fixture", FaceData(face), OfficeFontFaceDescriptor.FromStyle(style));
        }
        return options;
    }

    private static byte[] FaceData(string face) => File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(),
        "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-" + face + ".ttf"));

    private sealed class PlainProgramProvider : IOfficeFontProgramProvider {
        public bool TryLoad(OfficeFontProgramLoadRequest request,
#if NETCOREAPP3_0_OR_GREATER
            [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
            out OfficeFontProgramLoadResult? result) {
            var fonts = new OfficeFontFaceCollection();
            fonts.Add("Source", request.Bytes);
            result = new OfficeFontProgramLoadResult(new PlainProgram(fonts.Faces[0].Program), request.Bytes.Length, request.Bytes);
            return true;
        }
    }

    // Everything a font program must have, without the optional contract for bounded outlines.
    private sealed class PlainProgram(IOfficeFontProgram source) : IOfficeFontProgram {
        public string Fingerprint => source.Fingerprint;
        public string? DisplayName => source.DisplayName;
        public int? CollectionIndex => source.CollectionIndex;
        public int UnitsPerEm => source.UnitsPerEm;
        public bool IsOpenTypeCff => source.IsOpenTypeCff;
        public bool ProvidesComplexTextLayout => source.ProvidesComplexTextLayout;
        public double LineSpacingRatio => source.LineSpacingRatio;
        public byte[] GetFontDataForShaping() => source.GetFontDataForShaping();
        public bool HasGlyphs(string text) => source.HasGlyphs(text);
        public double Measure(string text, double fontSize) => source.Measure(text, fontSize);
        public IReadOnlyList<double> MeasureTextElements(IReadOnlyList<string> elements, double fontSize) => source.MeasureTextElements(elements, fontSize);
        public double LineHeight(double fontSize) => source.LineHeight(fontSize);
        public IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContours(string text, double x, double y, double fontSize) => source.GetTextContours(text, x, y, fontSize);
        public bool TryGetGlyphMetrics(int scalar, out int glyphId, out int advanceWidth) => source.TryGetGlyphMetrics(scalar, out glyphId, out advanceWidth);
        public double MeasureShapedText(string text, OfficeTextShapingResult result, double fontSize) => source.MeasureShapedText(text, result, fontSize);
        public IReadOnlyList<IReadOnlyList<OfficePoint>> GetShapedTextContours(string text, OfficeTextShapingResult result, double x, double y, double fontSize)
            => source.GetShapedTextContours(text, result, x, y, fontSize);
    }
}
