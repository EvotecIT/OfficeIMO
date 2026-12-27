using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Tests;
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
            different: Page(parentFont, "Parent", Frame(Content("Inner") + Content("Inner"))));

    /// <summary>Declaring the font on the top page as well makes it available there without changing any text.</summary>
    [Fact]
    public void FontUsedOnlyInNestedFrameReachesEveryOutput() {
        string html = "<p>Outer</p>" + Frame("<p>Middle</p>" + Frame(Page("OpenSans-Bold.ttf", "Nested")));
        AssertSameOutput(html, FontFace("OpenSans-Bold.ttf", "Nested") + html,
            different: "<p>Outer</p>" + Frame("<p>Middle</p>" + Frame(Content("Nested") + Content("Nested"))));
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

    /// <summary>Without installed fonts, a standard or installed family that only the page redefines still finds that font in the frame.</summary>
    [Theory]
    [InlineData("Courier")]
    [InlineData("Georgia")]
    [InlineData("Georgia", 600)]
    public void StandardFamilyDeclaredByPageKeepsItsFallbackInFrame(string family, int weight = 400) {
        string Html(string declared) => Page("OpenSans-Bold.ttf", declared, Frame("<p style='margin:0;font:" + weight + " 24px " + family + "'>" + Text + "</p>"));
        AssertSameOutput(Html(family), Html("Unique"), systemFonts: false);
    }

    /// <summary>PDF output replaces missing families with similar installed ones, never with a page's face of that name.</summary>
    [Theory]
    [InlineData("Courier", "Courier New")]
    [InlineData("Gelasio", "Georgia")]
    public void SubstituteForFrameFamilyIsNotTakenFromPage(string family, string substitute) {
        string Html(string declared, string declaredSubstitute) => Page("OpenSans-Bold.ttf", declaredSubstitute)
            + Page("OpenSans-Bold.ttf", declared, Frame("<p style='margin:0;font:24px " + family + "'>" + Text + "</p>"));
        AssertSameOutput(Html("Shared", substitute), Html("Shared", "Unique"), systemFonts: false);
        AssertSameOutput(Html(family, substitute), Html("Shared", "Unique"), systemFonts: false);
    }

    /// <summary>
    /// Formulas use the best known mathematical font by default, which must come from their own document. SVG output
    /// names that default without embedding the font on any page, so only the image and PDF output can show it.
    /// </summary>
    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public void FormulasUseTheMathFontOfTheirOwnDocument(bool frameDeclares, bool systemFonts) {
        string Html(string? parent, string? inner) => Formula("OpenSans-Bold.ttf", parent)
            + Frame(frameDeclares ? Formula("SourceSerif4-Regular.otf", inner) : "<math><mtext>" + Text + "</mtext></math>");
        // A null name declares a known mathematical family and leaves its use to the formula's default.
        static string Formula(string font, string? family) => FontFace(font, family ?? "'Cambria Math'")
            + "<math" + (family == null ? "" : " style='font-family:" + family + "'") + "><mtext>" + Text + "</mtext></math>";
        AssertSameOutput(Html(null, null), Html("Parent", "Inner"), checkSvg: false, systemFonts: systemFonts);
    }

    [Fact]
    public void FormulaFontInSvgImageUsesTheImagesOwnMathFont() {
        string Html(string? family) => Page("OpenSans-Bold.ttf", "Shared", Frame(FontFace("OpenSans-Bold.ttf", "'Cambria Math'")
            + "<img src='data:image/svg+xml;base64," + Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(
                "<svg xmlns='http://www.w3.org/2000/svg' width='200' height='30'>" + FontFace("SourceSerif4-Regular.otf", family ?? "'Cambria Math'")
                + "<text y='22' font-size='20' font-family='" + (family == null ? "math" : family + ", sans-serif") + "'>" + Text + "</text></svg>")) + "'>"));
        AssertSameOutput(Html(null), Html("Picture"));
    }

    /// <summary>
    /// Other viewers read the SVG too, so a font it does not embed keeps the name they can find it by, and never
    /// shares that name with a font the page embeds.
    /// </summary>
    [Theory]
    [InlineData("Courier", false)]
    [InlineData("Shared", true)]
    public void SvgNamesFontsItDoesNotEmbedAsTheirDocumentDoes(string family, bool frameDeclaresRestrictedFont) {
        string face = frameDeclaresRestrictedFont ? FontFace(WithoutEmbeddingPermission(ReadFont("SourceSerif4-Regular.otf")), family) : "";
        string svg = OfficeDrawingSvgExporter.ToSvg(Render(Page("OpenSans-Bold.ttf", family, Frame(face + "<p style='font:24px " + family + "'>Inner</p>")), systemFonts: false));
        string[] embedded = System.Text.RegularExpressions.Regex.Matches(svg, "@font-face\\{font-family:\"([^\"]+)\"")
            .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value).ToArray();
        ILookup<string, string> families = System.Xml.Linq.XElement.Parse(svg).Descendants()
            .Where(element => element.Attribute("font-family") != null && element.Value.Length > 0)
            .ToLookup(element => element.Value, element => OfficeFontFamilyParser.Parse(element.Attribute("font-family")!.Value)[0]);
        Assert.Equal(family, Assert.Single(families["Inner"].Distinct()));
        Assert.DoesNotContain(family, embedded);
        Assert.NotEmpty(families[Text]);
        Assert.All(families[Text], name => Assert.Contains(name, embedded));
    }

    [Fact]
    public void RenamedFrameFontKeepsItsRealNameInPdf() {
        string html = Page("OpenSans-Bold.ttf", "Shared", Frame(Page("SourceSerif4-Regular.otf", "Shared")));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions()).ToBytes());
        string[] fonts = pdf.GetPage(1).Letters.Select(letter => letter.FontName!).Distinct().ToArray();
        Assert.Contains(fonts, font => font.EndsWith("+SourceSerif4-Regular", StringComparison.Ordinal));
        Assert.DoesNotContain(fonts, font => font.Contains("officeimo", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void LongFamilyNameInFrameStillSelectsItsFont() =>
        AssertSameOutput(
            Page("OpenSans-Bold.ttf", new string('L', 240), Frame(Page("SourceSerif4-Regular.otf", new string('L', 240)))),
            Page("OpenSans-Bold.ttf", "Parent", Frame(Page("SourceSerif4-Regular.otf", "Inner"))),
            different: Page("OpenSans-Bold.ttf", "Parent", Frame(Content("Inner") + Content("Inner"))));

    /// <summary>
    /// A family that only the page declares is unknown in the frame, so its text uses the installed default font even
    /// when a document gives another font that name.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UnknownFamilyInFrameDoesNotUseAFaceNamedLikeTheDefault(bool parentDeclaresDefault) {
        string defaultFamily = new HtmlRenderOptions().DefaultFontFamily;
        string Html(string family, string declared = "") => (parentDeclaresDefault ? FontFace("OpenSans-Bold.ttf", defaultFamily) : "")
            + Page("OpenSans-Bold.ttf", "Shared", Frame(FontFace("SourceSerif4-Regular.otf", defaultFamily) + declared
                + "<p style='margin:0;font:24px " + family + "'>" + Text + "</p>"));
        // Neither the page's face nor the frame's may stand in for the installed default.
        foreach (string font in new[] { "OpenSans-Bold.ttf", "SourceSerif4-Regular.otf" })
            AssertSameOutput(Html("Shared"), Html("Undeclared"), different: Html("Borrowed", FontFace(font, "Borrowed")));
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
        AssertSameOutput(Html("Shared"), Html("Picture"), different: Html("Picture", declares: false), checkPdfFont: false);
    }

    [Fact]
    public void TextInMaskOfFrameUsesTheFramesFont() {
        string Html(string parent, string frame, string frameFont = "SourceSerif4-Regular.otf") => Page("OpenSans-Bold.ttf", parent,
            Frame(FontFace(frameFont, frame) + "<div style=\"width:200px;height:40px;background:red;mask-image:url(data:image/svg+xml;base64,"
                + Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='200' height='40'><text y='30' font-size='30' font-family='" + frame + "'>" + Text + "</text></svg>"))
                + ")\"></div>"));
        AssertSameOutput(Html("Shared", "Shared"), Html("Parent", "Inner"), different: Html("Parent", "Inner", "OpenSans-Bold.ttf"), checkPdfFont: false);
    }

    /// <summary>Bitmaps and recolored text take their font from the frame, also when the page filters the whole frame.</summary>
    [Theory]
    [InlineData("filter:blur(1px)", "")]
    [InlineData("filter:sepia(1)", "")]
    [InlineData("", "filter:blur(1px)")]
    [InlineData("", "filter:sepia(1)")]
    public void FilteredTextOfFrameUsesTheFramesFont(string inside, string outside) {
        string Html(string parent, string frame, string frameFont = "SourceSerif4-Regular.otf") => Page("OpenSans-Bold.ttf", parent,
            "<div style='" + outside + "'>" + Frame("<div style='" + inside + "'>" + Page(frameFont, frame) + "</div>") + "</div>");
        AssertSameOutput(Html("Shared", "Shared"), Html("Parent", "Inner"), different: Html("Parent", "Inner", "OpenSans-Bold.ttf"));
    }

    /// <summary>The warning for unchanged color glyphs depends on the font of the document that holds the text.</summary>
    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public void ColorGlyphWarningUsesTheFontOfTheFrame(bool frameHasColor, bool filtersFrame) {
        byte[] color = ManagedTextShapingTestAssets.CreateBitmapColorFont('A', sbix: false), plain = ReadFont("OpenSans-Bold.ttf");
        string filter = " style='filter:grayscale(1)'";
        string html = FontFace(frameHasColor ? plain : color, "Shared") + "<p style='font-family:Shared'>A</p><div" + (filtersFrame ? filter : "") + ">"
            + Frame(FontFace(frameHasColor ? color : plain, "Shared") + "<div" + (filtersFrame ? "" : filter) + "><p style='font-family:Shared'>A</p></div>") + "</div>";

        Assert.Equal(frameHasColor ? 1 : 0, HtmlRenderTestDriver.Render(html).Diagnostics.Count(item => item.Message.Contains("color glyphs", StringComparison.Ordinal)));
    }

    private static string FontFace(string font, string family) => FontFace(ReadFont(font), family);

    private static string FontFace(byte[] font, string family) =>
        "<style>@font-face{font-family:" + family + ";src:url('data:font/ttf;base64," + Convert.ToBase64String(font) + "')}</style>";

    private static byte[] ReadFont(string font) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", font));

    // Sets the OS/2 table's fsType to restricted-licence embedding.
    private static byte[] WithoutEmbeddingPermission(byte[] font) {
        int entry = Enumerable.Range(0, font[5]).Select(index => 12 + index * 16).Single(offset => font.AsSpan(offset, 4).SequenceEqual("OS/2"u8));
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16BigEndian(
            font.AsSpan((int)System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(entry + 8)) + 8), 2);
        return font;
    }

    private static string Page(string font, string family, string after = "") =>
        FontFace(font, family) + Content(family) + after + Content(family);

    // HTML text, a control label that keeps its authored font list, and SVG text take different routes to the encoders.
    private static string Content(string family) =>
        "<p style='margin:0;font:24px " + family + ",sans-serif'>" + Text + "</p>"
        + "<input style='font:16px " + family + ",sans-serif' value='" + Text + "'>"
        + "<svg width='200' height='30'><text y='22' font-size='20' font-family='" + family + "'>" + Text + "</text></svg>";

    private static string Frame(string html) =>
        "<iframe style='display:block;border:0;width:400px;height:300px' srcdoc=\"" + System.Net.WebUtility.HtmlEncode(html) + "\"></iframe>";

    /// <param name="different">A page whose text uses another font, which proves that the choice shows in every output.</param>
    private static void AssertSameOutput(string html, string expectedHtml, string? different = null, bool checkPdfFont = true, bool checkSvg = true, bool systemFonts = true) {
        OfficeDrawing actual = Render(html, systemFonts), expected = Render(expectedHtml, systemFonts);
        Assert.Multiple(
            () => Assert.True(OfficeDrawingRasterRenderer.ToPng(expected).SequenceEqual(OfficeDrawingRasterRenderer.ToPng(actual)), "The image differs."),
            () => Assert.True(!checkSvg || ReadSvg(expected).SequenceEqual(ReadSvg(actual)), "The SVG differs."),
            () => Assert.Equal(ReadPdf(expectedHtml, systemFonts), ReadPdf(html, systemFonts)));
        if (different == null) return;
        OfficeDrawing other = Render(different, systemFonts);
        Assert.Multiple(
            () => Assert.False(OfficeDrawingRasterRenderer.ToPng(expected).SequenceEqual(OfficeDrawingRasterRenderer.ToPng(other)), "The image ignores the font."),
            () => Assert.False(ReadSvg(expected).SequenceEqual(ReadSvg(other)), "The SVG ignores the font."),
            () => { if (checkPdfFont) Assert.NotEqual(ReadPdf(expectedHtml, systemFonts), ReadPdf(different, systemFonts)); });
    }

    private static OfficeDrawing Render(string html, bool systemFonts) =>
        HtmlRenderEngine.Render(HtmlConversionDocument.Parse(html), new HtmlRenderOptions { ViewportWidth = 500, SystemFontFallback = systemFonts }).Pages[0].CreateDrawing();

    private static byte[] ReadSvg(OfficeDrawing drawing) {
        Assert.True(OfficeSvgDrawingReader.TryRead(System.Text.Encoding.UTF8.GetBytes(OfficeDrawingSvgExporter.ToSvg(drawing)), out OfficeDrawing? read));
        return OfficeDrawingRasterRenderer.ToPng(read!);
    }

    private static string[] ReadPdf(string html, bool systemFonts) {
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(HtmlConversionDocument.Parse(html).ToPdf(new HtmlPdfExportOptions { SystemFontFallback = systemFonts }).ToBytes());
        return pdf.GetPage(1).Letters.Select(letter => letter.Value + " " + letter.Width.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture)
            + " " + letter.StartBaseLine.X.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture)).ToArray();
    }
}
