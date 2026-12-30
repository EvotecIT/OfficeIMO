using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingSvgTextOutlinesTests {
    private const string Latin = "Carlito Fixture";
    private const string Hindi = "Devanagari Fixture";
    private const string Arabic = "Arabic Fixture";

    public static IEnumerable<object[]> Layouts() => LayoutCases.Keys.Select(name => new object[] { name });

    private static readonly Dictionary<string, Action<OfficeDrawing>> LayoutCases = new() {
        ["wrapped"] = d => Text(d, "Several words that need more than one line, as in a paragraph.", OfficeAlignment.Center, wrap: true),
        ["single line"] = d => Text(d, "Café naïve – fi", OfficeAlignment.Right),
        ["overflowing line"] = d => Text(d, "This single line is far too long for the frame that holds it", OfficeAlignment.Left),
        ["shrunk"] = d => d.AddText("Shrunk to fit its frame", 20, 20, 90, 24, new OfficeFontInfo(Latin, 30), OfficeColor.Navy, shrinkToFit: true),
        ["rotated and mirrored"] = d => d.AddText("Turned and wrapped text", 60, 40, 100, 90, new OfficeFontInfo(Latin, 18), OfficeColor.Navy,
            OfficeAlignment.Center, verticalAlignment: OfficeTextVerticalAlignment.Center, rotationDegrees: 25, rotationCenterX: 110, rotationCenterY: 85,
            wrapText: true, flipHorizontal: true, padding: new OfficeTextPadding(4, 6, 4, 6)),
        ["single underline"] = d => Styled(d, OfficeTextDecorationStyle.Single, OfficeTextDecorationStyle.None),
        ["double underline"] = d => Styled(d, OfficeTextDecorationStyle.Double, OfficeTextDecorationStyle.Single),
        ["dashed underline"] = d => Styled(d, OfficeTextDecorationStyle.Dashed, OfficeTextDecorationStyle.None),
        ["wavy underline"] = d => Styled(d, OfficeTextDecorationStyle.Wavy, OfficeTextDecorationStyle.None),
        ["synthetic translucent"] = d => d.AddText("Bold", 20, 20, 200, 60,
            new OfficeFontInfo(Latin, 40, OfficeFontStyle.Bold | OfficeFontStyle.Italic | OfficeFontStyle.Underline), OfficeColor.FromRgba(200, 0, 0, 120)),
        ["rich text"] = d => d.AddRichText(new[] {
            new OfficeRichTextRun("Red bold ", OfficeLength.Points(18), OfficeColor.Red, bold: true, fontFamily: Latin),
            new OfficeRichTextRun("on yellow", OfficeLength.Points(24), OfficeColor.Blue, fontFamily: Latin, backgroundColor: OfficeColor.Yellow),
            new OfficeRichTextRun(" and struck text that wraps", OfficeLength.Points(16), OfficeColor.Green, fontFamily: Latin, strikethrough: true)
        }, 10, 10, 160, 130, OfficeAlignment.Justify, rotationDegrees: 5, rotationCenterX: 90, rotationCenterY: 75),
        ["vertical"] = d => d.AddVerticalText("ABC", 100, 10, 40, 140, new OfficeFontInfo(Latin, 24, OfficeFontStyle.Underline), OfficeColor.Navy),
        ["Devanagari"] = d => d.AddText("क्षत्रिय हिन्दी में लिखा पाठ", 10, 10, 120, 130, new OfficeFontInfo(Hindi, 24), OfficeColor.Navy, wrapText: true),
        ["Arabic with Latin"] = d => d.AddText("السلام عليكم OfficeIMO", 10, 10, 140, 130, new OfficeFontInfo(Arabic + ", " + Latin, 24), OfficeColor.Navy, OfficeAlignment.Right, wrapText: true)
    };

    [Theory]
    [MemberData(nameof(Layouts))]
    public void OutlinedTextLooksLikeTheRasterOutput(string layout) {
        OfficeDrawing drawing = CreateDrawing();
        LayoutCases[layout](drawing);
        drawing.TextShapingProvider = OfficeManagedTextShapingProvider.Instance;
        drawing.SvgTextAsPaths = true;

        string svg = OfficeDrawingSvgExporter.ToSvg(drawing, 2D);
        Assert.DoesNotContain("<text", svg);
        Assert.DoesNotContain("data:font", svg);
        AssertLooksLikeRaster(drawing, svg);
    }

    [Theory]
    [InlineData(0D)]
    [InlineData(90D)]
    public void ShapedVerticalTextIsClippedToItsFrame(double rotation) {
        OfficeDrawing drawing = CreateDrawing();
        drawing.TextShapingProvider = new VerticalProvider();
        drawing.AddDrawing(new OfficeDrawing(240, 160).AddVerticalText("ABCDEF", 100, 10, 40, 100,
            new OfficeFontInfo(Latin, 30, OfficeFontStyle.Underline), OfficeColor.Navy), 0, 0, new OfficeImageFrameTransform(rotation, 120, 80));
        drawing.SvgTextAsPaths = true;

        string svg = OfficeDrawingSvgExporter.ToSvg(drawing, 2D);
        Assert.DoesNotContain("<text", svg);
        AssertLooksLikeRaster(drawing, svg);
    }

    [Fact]
    public void ScriptsThatNeedAShaperAreShapedWithoutASuppliedOne() {
        OfficeDrawing drawing = CreateDrawing();
        LayoutCases["Devanagari"](drawing);
        drawing.SvgTextAsPaths = true;
        string svg = OfficeDrawingSvgExporter.ToSvg(drawing, 2D);

        Assert.DoesNotContain("<text", svg);
        drawing.TextShapingProvider = OfficeManagedTextShapingProvider.Instance;
        AssertLooksLikeRaster(drawing, svg);
    }

    [Fact]
    public void TextWithoutARegisteredOutlineStaysText() {
        OfficeDrawing drawing = CreateDrawing();
        Text(drawing, "Known", OfficeAlignment.Left);
        Text(drawing, "Partly 漢字 known", OfficeAlignment.Left, wrap: true);
        drawing.SvgTextAsPaths = true;

        XElement svg = XElement.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));

        Assert.Equal("Known", Assert.Single(svg.Descendants(), e => e.Attribute("aria-label") != null).Attribute("aria-label")!.Value);
        Assert.Contains("漢字", string.Concat(svg.Descendants().Where(e => e.Name.LocalName == "text").Select(e => e.Value)));
    }

    [Fact]
    public void OutlinedRichTextKeepsItsLinks() {
        OfficeDrawing drawing = CreateDrawing();
        drawing.AddRichText(new[] {
            new OfficeRichTextRun("Read ", OfficeLength.Points(18), OfficeColor.Black, fontFamily: Latin),
            new OfficeRichTextRun("the guide", OfficeLength.Points(18), OfficeColor.Blue, underline: true, fontFamily: Latin) { LinkUri = "https://example.com/guide" }
        }, 10, 10, 220, 60);
        drawing.SvgTextAsPaths = true;

        XElement svg = XElement.Parse(OfficeDrawingSvgExporter.ToSvg(drawing));

        XElement block = Assert.Single(svg.Elements());
        Assert.Equal(("group", "Read the guide"), (block.Attribute("role")?.Value, block.Attribute("aria-label")?.Value));
        XElement[] links = block.Elements().Where(e => e.Name.LocalName == "a").ToArray();
        Assert.All(links, link => Assert.Equal("https://example.com/guide", link.Attribute("href")?.Value));
        Assert.Equal("the guide", string.Concat(links.Select(link => link.Attribute("aria-label")?.Value)));
        Assert.All(links, link => Assert.NotEmpty(link.Elements()));
    }

    private static OfficeDrawing CreateDrawing() {
        var drawing = new OfficeDrawing(240, 160);
        drawing.Fonts.Add(Latin, Font("Carlito-Regular.ttf"));
        drawing.Fonts.Add(Hindi, Font("NotoSansDevanagari-Regular.ttf"));
        drawing.Fonts.Add(Arabic, Font("NotoSansArabic-Regular.ttf"));
        return drawing;
    }

    private static byte[] Font(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "TestAssets", name));

    private static void Text(OfficeDrawing drawing, string text, OfficeAlignment alignment, bool wrap = false) =>
        drawing.AddText(text, 20, 20, 140, 120, new OfficeFontInfo(Latin, 20), OfficeColor.Navy, alignment, wrapText: wrap);

    private static void Styled(OfficeDrawing drawing, OfficeTextDecorationStyle underline, OfficeTextDecorationStyle strikethrough) =>
        drawing.AddStyledText("Decorated text on two lines", 20, 20, 140, 120, new OfficeFontInfo(Latin, 24), OfficeColor.Navy, OfficeAlignment.Left, null,
            OfficeTextVerticalAlignment.Top, 0, null, null, true, false, false, false, false, null, null, underline, strikethrough, OfficeTextBaseline.Normal);

    // Both images are painted by the same renderer: one from the text, the other from the paths of the SVG.
    private static void AssertLooksLikeRaster(OfficeDrawing drawing, string svg) {
        Assert.True(OfficeSvgDrawingReader.TryRead(System.Text.Encoding.UTF8.GetBytes(svg), out OfficeDrawing? read));
        OfficeRasterImage expected = Render(drawing, 2D), actual = Render(read!, 2D * drawing.Width / read!.Width);
        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        long ink = 0L, difference = 0L;
        for (int y = 0; y < expected.Height; y++) for (int x = 0; x < expected.Width; x++) {
            OfficeColor a = expected.GetPixel(x, y), b = actual.GetPixel(x, y);
            ink += 765 - a.R - a.G - a.B;
            difference += Math.Abs(a.R - b.R) + Math.Abs(a.G - b.G) + Math.Abs(a.B - b.B);
        }
        Assert.True(ink > 0L);
        Assert.True(difference < ink * 0.03D, $"The outlines differ from the raster output by {(double)difference / ink:P1} of its ink.");
    }

    private static OfficeRasterImage Render(OfficeDrawing drawing, double scale) =>
        OfficeDrawingRasterRenderer.Render(drawing, new OfficeDrawingRasterRenderOptions { Scale = scale, Background = OfficeColor.White });

    // Places the glyphs of vertical runs below each other, as a host shaper does.
    private sealed class VerticalProvider : IOfficeTextShapingProvider {
        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) {
            if (request.Direction != OfficeTextDirection.TopToBottom) return null;
            OfficeTrueTypeFont font = OfficeTrueTypeFont.LoadOrNull(request.FontData)!;
            return new OfficeTextShapingResult(request.Text.Select((character, index) => {
                Assert.True(font.TryGetGlyphMetrics(character, out int glyph, out _));
                return new OfficeShapedGlyph(glyph, character.ToString(), index, advanceWidth: 0, advanceHeight: -request.UnitsPerEm, offsetX: 0, offsetY: 0);
            }).ToArray(), OfficeTextDirection.TopToBottom);
        }
    }

    [Fact]
    public void RasterOutputStrokesTextWithoutADeclaredAdvance() {
        OfficeDrawing drawing = CreateDrawing();
        drawing.AddText("Outline", 10D, 10D, 200D, 60D, new OfficeFontInfo(Latin, 40D), OfficeColor.White, wrapText: false);
        drawing.SetLastTextOutlineStroke(OfficeColor.Red, 2D, fillSuppressed: false);

        OfficeRasterImage image = Render(drawing, 1D);

        int red = 0;
        for (int y = 0; y < image.Height; y++)
            for (int x = 0; x < image.Width; x++)
                if (image.GetPixel(x, y) is { R: > 200, G: < 60, B: < 60 }) red++;
        Assert.True(red > 50, "The stroke is missing.");
    }
}
