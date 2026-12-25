using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class HtmlFrameFontTests {
    private const string Text = "Hamburg";

    /// <summary>
    /// Every document resolves font names on its own, so giving each document's family a unique name must not
    /// change any output. Each page is compared with that unambiguous spelling of itself.
    /// </summary>
    [Theory]
    [InlineData("OpenSans-Bold.ttf", "SourceSerif4-Regular.otf")]
    [InlineData("SourceSerif4-Regular.otf", "OpenSans-Bold.ttf")]
    public void SameFamilyNameKeepsEachDocumentsOwnFont(string parentFont, string frameFont) =>
        AssertSameOutput(
            Page(parentFont, "Shared", Frame(Page(frameFont, "Shared"))),
            Page(parentFont, "Parent", Frame(Page(frameFont, "Inner"))),
            withoutFrameFont: Page(parentFont, "Parent", Frame(Content("Inner") + Content("Inner"))));

    /// <summary>Declaring the font on the top page as well makes it available there without changing any text.</summary>
    [Fact]
    public void FontUsedOnlyInNestedFrameReachesEveryOutput() {
        string html = "<p>Outer</p>" + Frame("<p>Middle</p>" + Frame(Page("OpenSans-Bold.ttf", "Nested")));
        AssertSameOutput(html, FontFace("OpenSans-Bold.ttf", "Nested") + html);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void FontDeclaredByOneDocumentIsNotUsedByTheOther(bool parentDeclares) {
        string Html(string family) => parentDeclares
            ? Page("OpenSans-Bold.ttf", family, Frame(Content("Shared")))
            : Content("Shared") + Frame(Page("OpenSans-Bold.ttf", family)) + Content("Shared");
        AssertSameOutput(Html("Shared"), Html("Unique"));
    }

    [Fact]
    public void LongFamilyNameInFrameStillSelectsItsFont() =>
        AssertSameOutput(
            Page("OpenSans-Bold.ttf", new string('L', 240), Frame(Page("SourceSerif4-Regular.otf", new string('L', 240)))),
            Page("OpenSans-Bold.ttf", "Parent", Frame(Page("SourceSerif4-Regular.otf", "Inner"))),
            withoutFrameFont: Page("OpenSans-Bold.ttf", "Parent", Frame(Content("Inner") + Content("Inner"))));

    /// <summary>
    /// A family that only the page declares is unknown in the frame, so its text uses the installed default font even
    /// when a document gives another font that name.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnknownFamilyInFrameDoesNotUseAFaceNamedLikeTheDefault(bool parentDeclaresDefault) {
        string defaultFamily = new HtmlRenderOptions().DefaultFontFamily;
        string Html(string family) => (parentDeclaresDefault ? FontFace("OpenSans-Bold.ttf", defaultFamily) : "")
            + Page("OpenSans-Bold.ttf", "Shared", Frame(FontFace("SourceSerif4-Regular.otf", defaultFamily)
                + "<p style='margin:0;font:24px " + family + "'>" + Text + "</p>"));
        AssertSameOutput(Html("Shared"), Html("Undeclared"));
    }

    /// <summary>
    /// An SVG image's embedded font belongs to that image alone, whatever the documents around it declare. PDF output
    /// does not read such fonts on any page, so only the image and SVG output can show it.
    /// </summary>
    [Theory]
    [InlineData("Unused")]
    [InlineData("Shared")]
    public void SvgImageInFrameKeepsItsOwnFont(string frameFamily) {
        string Html(string svgFamily, bool declares = true) => Page("OpenSans-Bold.ttf", "Shared", Frame(
            FontFace("OpenSans-Bold.ttf", frameFamily) + "<img src='data:image/svg+xml;base64," + Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(
                "<svg xmlns='http://www.w3.org/2000/svg' width='200' height='30'>" + (declares ? FontFace("SourceSerif4-Regular.otf", svgFamily) : "")
                + "<text y='22' font-size='20' font-family='" + svgFamily + "'>" + Text + "</text></svg>")) + "'>"));
        AssertSameOutput(Html("Shared"), Html("Picture"), withoutFrameFont: Html("Picture", declares: false), checkPdfFont: false);
    }

    private static string FontFace(string font, string family) =>
        "<style>@font-face{font-family:" + family + ";src:url('data:font/ttf;base64," + Convert.ToBase64String(
            File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", font))) + "')}</style>";

    private static string Page(string font, string family, string after = "") =>
        FontFace(font, family) + Content(family) + after + Content(family);

    // HTML text, a control label that keeps its authored font list, and SVG text take different routes to the encoders.
    private static string Content(string family) =>
        "<p style='margin:0;font:24px " + family + ",sans-serif'>" + Text + "</p>"
        + "<input style='font:16px " + family + ",sans-serif' value='" + Text + "'>"
        + "<svg width='200' height='30'><text y='22' font-size='20' font-family='" + family + "'>" + Text + "</text></svg>";

    private static string Frame(string html) =>
        "<iframe style='display:block;border:0;width:400px;height:300px' srcdoc=\"" + System.Net.WebUtility.HtmlEncode(html) + "\"></iframe>";

    /// <param name="withoutFrameFont">The expected page without its inner font, which proves that the font shows in every output.</param>
    private static void AssertSameOutput(string html, string expectedHtml, string? withoutFrameFont = null, bool checkPdfFont = true) {
        OfficeDrawing actual = Render(html), expected = Render(expectedHtml);
        Assert.Multiple(
            () => Assert.True(OfficeDrawingRasterRenderer.ToPng(expected).SequenceEqual(OfficeDrawingRasterRenderer.ToPng(actual)), "The image differs."),
            () => Assert.True(ReadSvg(expected).SequenceEqual(ReadSvg(actual)), "The SVG differs."),
            () => Assert.Equal(ReadPdf(expectedHtml), ReadPdf(html)));
        if (withoutFrameFont == null) return;
        OfficeDrawing without = Render(withoutFrameFont);
        Assert.Multiple(
            () => Assert.False(OfficeDrawingRasterRenderer.ToPng(expected).SequenceEqual(OfficeDrawingRasterRenderer.ToPng(without)), "The image ignores the font."),
            () => Assert.False(ReadSvg(expected).SequenceEqual(ReadSvg(without)), "The SVG ignores the font."),
            () => { if (checkPdfFont) Assert.NotEqual(ReadPdf(expectedHtml), ReadPdf(withoutFrameFont)); });
    }

    private static OfficeDrawing Render(string html) =>
        HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions { ViewportWidth = 500 }).Pages[0].CreateDrawing();

    private static byte[] ReadSvg(OfficeDrawing drawing) {
        Assert.True(OfficeSvgDrawingReader.TryRead(System.Text.Encoding.UTF8.GetBytes(OfficeDrawingSvgExporter.ToSvg(drawing)), out OfficeDrawing? read));
        return OfficeDrawingRasterRenderer.ToPng(read!);
    }

    private static string[] ReadPdf(string html) {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions()).ToBytes());
        return pdf.GetPage(1).Letters.Select(letter => letter.Value + " " + letter.Width.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture)
            + " " + letter.StartBaseLine.X.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture)).ToArray();
    }
}
