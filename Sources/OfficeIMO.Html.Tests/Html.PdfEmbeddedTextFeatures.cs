using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Tests;
using PdfCore = OfficeIMO.Pdf;
using Xunit;
using OfficeIMO.TestSupport;

namespace OfficeIMO.Html.Tests;

public sealed class HtmlPdfEmbeddedTextFeatureTests {
    [Theory]
    [InlineData("Khmer", "ខ្មែរ ស្រឡាញ់")]
    [InlineData("Myanmar", "မင်္ဂလာပါ")]
    public void SynthesizedStylesKeepComplexScriptsShaped(string script, string text) {
        byte[] font = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Drawing.Tests",
            "TestAssets", "KhmerMyanmar", "NotoSans" + script + "-Regular.ttf"));
        string html = "<style>@font-face{font-family:Script;src:url('data:font/ttf;base64," + Convert.ToBase64String(font)
            + "')}p{margin:0;font:24px Script}</style><p>" + text + "</p><p><b>" + text + "</b></p><p><i>" + text + "</i></p>";

        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(
            new HtmlPdfExportOptions { SystemFontFallback = false });

        Assert.False(result.Report.HasLoss);
        string[] lines = PdfCore.PdfDocument.Load(result.ToBytes()).ExtractText()
            .Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(new[] { text, text, text }, lines.Select(line => line.Trim()));
    }

    [Theory]
    [InlineData(false, "font-kerning:none")]
    [InlineData(false, "font-feature-settings:'liga' 1")]
    [InlineData(false, "font-variant-numeric:tabular-nums")]
    [InlineData(true, "font-kerning:none")]
    [InlineData(true, "font-feature-settings:'liga' 1")]
    [InlineData(true, "font-variant-numeric:tabular-nums")]
    public void StaticFontFeaturesRemainEmbeddedUnderTheOutlineCommandLimit(bool cff, string features) {
        byte[] font = cff
            ? File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "SourceSansPro-Regular.otf"))
            : ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i');
        string html = "<style>@font-face{font-family:FeatureFont;src:url('data:font/"
            + (cff ? "otf" : "ttf") + ";base64," + Convert.ToBase64String(font)
            + "')}p{margin:0;font:32px FeatureFont;" + features + "}</style><p>fi</p>";
        var options = new HtmlPdfExportOptions { MaxOutlinedTextPathCommands = 1 };

        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();

        Assert.Equal("fi", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Trim());
        Assert.Contains(cff ? "/FontFile3 " : "/FontFile2 ", PdfSyntaxText.Read(pdf), StringComparison.Ordinal);
        Assert.DoesNotContain(result.Report.Warnings, warning => warning.Code == HtmlPdfDiagnosticCodes.FontProgramOutlined);
    }

    [Theory]
    [InlineData("variable", "<p>Variable <a href='https://example.com/'>office</a> AVATAR <sup>12</sup></p>", "Variable office AVATAR\n12")]
    [InlineData("variable", "<p style='font-weight:900;font-style:italic;letter-spacing:2px;color:rgba(200,0,0,.5)'>Styled office</p>", "Styled office")]
    [InlineData("variable", "<svg width='300' height='50'><text x='5' y='35' font-family='Embedded' font-size='28'>Drawing office</text></svg>", "Drawing office")]
    [InlineData("cff2", "<p>$$$</p>", "$$$")]
    [InlineData("static", "<svg width='300' height='50'><text x='5' y='35' font-family='Embedded' font-size='28' font-style='italic' font-weight='bold'>Drawing office</text></svg>", "Drawing office")]
    [InlineData("static", "<p style=\"font-weight:bold;font-style:italic;font-feature-settings:'liga' 1\">office</p>", "office")]
    [InlineData("bidi", "<p style='word-spacing:2px'>Left \u05E9\u05DC\u05D5\u05DD 42</p>", "Left \u05E9\u05DC\u05D5\u05DD 42")]
    [InlineData("collection", "<p>OfficeIMO 0123456789</p>", "OfficeIMO 0123456789")]
    public void ShapedTextIsEmbeddedAndLooksLikeItsOutlines(string font, string body, string text) {
        byte[] data = font switch {
            "variable" => ReadFont("RobotoFlex.ttf"),
            "cff2" => ReadFont("AdobeVFPrototype-Subset.otf"),
            "static" => ReadFont("Carlito-Regular.ttf"),
            "collection" => ManagedTextShapingTestAssets.CreateFontCollection("OfficeIMO 0123456789".Select(character => (int)character).ToArray()),
            _ => ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(true,
                "Left \u05E9\u05DC\u05D5\u05DD 42".Distinct().Select(character => (int)character).ToArray())
        };
        HtmlConversionDocument Source(byte[] program) => HtmlConversionDocument.Parse(
            "<html lang='en'><style>@font-face{font-family:Embedded;src:url('data:font/ttf;base64," + Convert.ToBase64String(program)
            + "')}@page{size:320px 120px;margin:8px}body{margin:0}p{margin:0;font:28px Embedded}</style>" + body + "</html>");
        // The command limit makes any remaining outline a reported loss.
        var options = new HtmlPdfExportOptions { SystemFontFallback = false, MaxOutlinedTextPathCommands = 1 };
        if (font is "variable" or "cff2") options.Fonts.FontVariationResolver = _ => new Dictionary<string, float> { ["wght"] = 725F };

        PdfCore.PdfDocumentConversionResult result = Source(data).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();

        Assert.DoesNotContain(result.Report.Warnings, warning => warning.Code == HtmlPdfDiagnosticCodes.FontProgramOutlined
            || warning.Code == HtmlPdfDiagnosticCodes.FontOutlineBudgetApproximated);
        Assert.Contains(font == "cff2" ? "/FontFile3 " : "/FontFile2 ", PdfSyntaxText.Read(pdf), StringComparison.Ordinal);
        Assert.Equal(text, PdfCore.PdfReadDocument.Open(pdf).ExtractText().Trim());

        // The generated fonts are compared with the page itself, the others with the same font when it must not be embedded.
        OfficeRasterImage actual = Rasterize(PdfCore.PdfDocument.Load(pdf).Render.Drawing(1), 4D), expected;
        if (font is "variable" or "cff2" or "static") {
            options.MaxOutlinedTextPathCommands = 100_000;
            PdfCore.PdfDocumentConversionResult outlined = Source(ManagedTextShapingTestAssets.ForbidEmbedding(data)).ConvertToPdfWithEvidence(options);
            expected = Rasterize(PdfCore.PdfDocument.Load(outlined.ToBytes()).Render.Drawing(1), 4D);
            Assert.Contains(outlined.Report.Warnings, warning => warning.Code == HtmlPdfDiagnosticCodes.FontProgramOutlined);
        } else {
            expected = Rasterize(HtmlRenderEngine.Render(Source(data), options).Pages[0].CreateDrawing(), 3D);
        }
        int ink = 0;
        long difference = 0;
        for (int y = 0; y < expected.Height; y++) {
            for (int x = 0; x < expected.Width; x++) {
                ink += 255 - expected.GetPixel(x, y).G;
                difference += Math.Abs(expected.GetPixel(x, y).G - actual.GetPixel(x, y).G);
            }
        }
        Assert.True(ink > 0);
        // Only edge pixels may differ, a little more where a stroke makes the synthetic bold.
        Assert.InRange(difference / (double)ink, 0D, body.IndexOf("bold", StringComparison.Ordinal) >= 0 ? 0.18D : 0.12D);

        static OfficeRasterImage Rasterize(OfficeDrawing drawing, double scale) =>
            OfficeDrawingRasterRenderer.Render(drawing, scale, OfficeColor.White);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReorderedLeftToRightGlyphsKeepTheirSourceText(bool oneCluster) {
        var options = new HtmlPdfExportOptions { SystemFontFallback = false, TextShapingProvider = new SwappingProvider(oneCluster) };
        options.Fonts.Add("Swapped", ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(true, 'A', 'B'));
        byte[] pdf = HtmlConversionDocument.Parse("<p style='margin:0;font:32px Swapped'>AB</p>").ConvertToPdfWithEvidence(options).ToBytes();

        Assert.Contains("/FontFile2 ", PdfSyntaxText.Read(pdf), StringComparison.Ordinal);
        Assert.Equal("AB", PdfCore.PdfReadDocument.Open(pdf).ExtractText().Trim());
        Assert.Contains(PdfCore.PdfDocument.Load(pdf).Render.Drawing(1).Elements, element => element is OfficeDrawingGroup { ActualText: "AB" });
    }

    [Fact]
    public void RightToLeftRunReadsAsPaintedWithoutReplacementText() {
        const string text = "\u05E9\u05DC\u05D5\u05DD";
        var options = new HtmlPdfExportOptions { SystemFontFallback = false };
        options.Fonts.Add("Hebrew", ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(true, text.Select(character => (int)character).ToArray()));
        byte[] pdf = HtmlConversionDocument.Parse("<p dir='rtl' style='margin:0;font:32px Hebrew'>" + text + "</p>").ConvertToPdfWithEvidence(options).ToBytes();

        Assert.Equal(text, PdfCore.PdfReadDocument.Open(pdf).ExtractText().Trim());
        // Other readers turn the letters of a replacement text around once more.
        Assert.DoesNotContain(PdfCore.PdfReadDocument.Open(pdf).Pages[0].GetTextSpans(), static span => span.HasActualText);
    }

    [Fact]
    public void CollectionFaceIsAValidStandaloneFont() {
        Assert.True(OfficeTrueTypeFont.TryLoad(ManagedTextShapingTestAssets.CreateFontCollection('A', 'B'), out OfficeTrueTypeFont? face, 1));
        Assert.True(((IOfficeGlyphRunFontProgram)face!).TryGetStaticFontData(out byte[] data));

        uint sum = 0;
        for (int index = 0; index < data.Length; index += 4)
            sum = unchecked(sum + (uint)(data[index] << 24 | data[index + 1] << 16 | data[index + 2] << 8 | data[index + 3]));
        Assert.Equal(0xB1B0AFBAU, sum);
        Assert.True(OfficeTrueTypeFont.TryLoad(data, out _));
    }

    [Fact]
    public void VariableGlyphThatCannotBeASimpleGlyphKeepsItsOutlines() {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "RobotoFlex.ttf"));
        SpreadComposite(font, '\u0388');
        var options = new HtmlPdfExportOptions { SystemFontFallback = false };
        options.Fonts.FontVariationResolver = _ => new Dictionary<string, float> { ["wght"] = 725F };
        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(
            "<style>@font-face{font-family:Embedded;src:url('data:font/ttf;base64," + Convert.ToBase64String(font)
            + "')}p{font:32px Embedded}</style><p>\u0388</p>").ConvertToPdfWithEvidence(options);

        Assert.Contains(result.Report.Warnings, warning => warning.Code == HtmlPdfDiagnosticCodes.FontProgramOutlined);
        Assert.Equal("\u0388", PdfCore.PdfReadDocument.Open(result.ToBytes()).ExtractText().Trim());
    }

    // Moves the first two components apart by more than a simple glyph can store between two points.
    private static void SpreadComposite(byte[] font, char character) {
        Assert.True(OfficeTrueTypeFont.TryLoad(font, out OfficeTrueTypeFont? program));
        Assert.True(((IOfficeFontProgram)program!).TryGetGlyphMetrics(character, out int glyph, out _));
        int U16(int offset) => font[offset] << 8 | font[offset + 1];
        int U32(int offset) => U16(offset) << 16 | U16(offset + 2);
        int Table(string tag) {
            for (int record = 12; ; record += 16)
                if (Encoding.ASCII.GetString(font, record, 4) == tag) return U32(record + 8);
        }
        void Put(int offset, short value) {
            font[offset] = unchecked((byte)(value >> 8));
            font[offset + 1] = unchecked((byte)value);
        }
        int location = Table("loca"), component = Table("glyf") + 10
            + (U16(Table("head") + 50) == 0 ? U16(location + glyph * 2) * 2 : U32(location + glyph * 4));
        Assert.Equal(0x0023, U16(component) & 0x00EB);
        Put(component + 4, -20_000);
        Assert.Equal(0x0003, U16(component + 8) & 0x00CB);
        Put(component + 12, 20_000);
    }

    [Fact]
    public void TranslucentTextBesideAColorGlyphKeepsItsOpacity() {
        var options = new HtmlPdfExportOptions { SystemFontFallback = false };
        options.Fonts.Add("ColorLigature", ManagedTextShapingTestAssets.CreateColorLigatureFont('f', 'i'));
        byte[] pdf = HtmlConversionDocument.Parse("<p style='margin:0;font:64px ColorLigature;color:rgba(0,0,0,.4)'>ffi</p>")
            .ConvertToPdfWithEvidence(options).ToBytes();

        Assert.True(CountPixels(pdf, color => color.R == color.G && color.G == color.B && color.R is > 150 and < 156) > 500, "The plain letter is painted at 40% black.");
    }

    // Half-transparent artwork in half-transparent text is painted at a quarter.
    [Fact]
    public void TextOpacityAppliesToAFinishedGlyphPicture() {
        const string document = "<svg xmlns='http://www.w3.org/2000/svg'><rect id='glyph1' y='-800' width='800' height='800' fill='#f00' fill-opacity='.5'/></svg>";
        var options = new HtmlPdfExportOptions { SystemFontFallback = false };
        options.Fonts.Add("Picture", ManagedTextShapingTestAssets.CreateSvgColorFont('A', document));
        byte[] pdf = HtmlConversionDocument.Parse("<p style='margin:0;font:64px Picture;color:rgba(0,0,0,.5)'>A</p>").ConvertToPdfWithEvidence(options).ToBytes();

        Assert.True(CountPixels(pdf, color => color.R == 255 && color.G is > 185 and < 197 && color.B == color.G) > 500);
        Assert.Equal("A", PdfCore.PdfReadDocument.Open(pdf).ExtractText().Trim());
    }

    [Theory]
    [InlineData(".5", 120, 135)]
    [InlineData("0", 255, 255)]
    public void TextOpacityAppliesToOutlinedColorGlyphs(string alpha, int minimum, int maximum) {
        var options = new HtmlPdfExportOptions { SystemFontFallback = false };
        options.Fonts.Add("Color", ManagedTextShapingTestAssets.ForbidEmbedding(ManagedTextShapingTestAssets.CreateColrV1Font('A', withOs2: true)));
        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse("<p style='margin:0;font:64px Color;color:rgba(0,0,0," + alpha + ")'>A</p>").ConvertToPdfWithEvidence(options);

        Assert.Contains(result.Report.Warnings, warning => warning.Code == HtmlPdfDiagnosticCodes.FontProgramOutlined);
        Assert.True(CountPixels(result.ToBytes(), color => color.R == 255 && color.G == color.B && color.G >= minimum && color.G <= maximum) > 300);
        Assert.Equal(0, CountPixels(result.ToBytes(), color => color.G < minimum && color.B < minimum));
    }

    [Fact]
    public void VariableColorFontKeepsItsColors() {
        byte[] data = ReadFont("RobotoFlex.ttf");
        Assert.True(OfficeTrueTypeFont.LoadOrNull(data)!.TryGetGlyphMetrics('O', out int glyph, out _));
        // One COLR v0 glyph with one layer in the first palette color, red.
        byte[] colr = { 0, 0, 0, 1, 0, 0, 0, 14, 0, 0, 0, 20, 0, 1, (byte)(glyph >> 8), (byte)glyph, 0, 0, 0, 1, (byte)(glyph >> 8), (byte)glyph, 0, 0 };
        byte[] cpal = { 0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 14, 0, 0, 0, 0, 255, 255 };
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal) { ["COLR"] = colr, ["CPAL"] = cpal };
        for (int record = 12; record < 12 + (data[4] << 8 | data[5]) * 16; record += 16) {
            int Read(int offset) => data[offset] << 24 | data[offset + 1] << 16 | data[offset + 2] << 8 | data[offset + 3];
            tables[System.Text.Encoding.ASCII.GetString(data, record, 4)] = data.AsSpan(Read(record + 8), Read(record + 12)).ToArray();
        }
        var options = new HtmlPdfExportOptions { SystemFontFallback = false };
        options.Fonts.FontVariationResolver = _ => new Dictionary<string, float> { ["wght"] = 725F };
        options.Fonts.Add("Variable", OfficeTrueTypeFont.WriteFontFile(tables));
        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse("<p style='margin:0;font:64px Variable'>O</p>").ConvertToPdfWithEvidence(options);

        Assert.DoesNotContain(result.Report.Warnings, warning => warning.Code == HtmlPdfDiagnosticCodes.FontProgramOutlined);
        Assert.True(CountPixels(result.ToBytes(), color => color.R == 255 && color.G == 0 && color.B == 0) > 300);
    }

    [Fact]
    public void OutlinedColorDrawingsCountTowardsTheOutlineLimit() {
        var options = new HtmlPdfExportOptions { SystemFontFallback = false, MaxOutlinedTextPathCommands = 6 };
        options.Fonts.Add("Color", ManagedTextShapingTestAssets.ForbidEmbedding(ManagedTextShapingTestAssets.CreateColrV1Font('A', withOs2: true)));
        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse("<p style=\"font:64px Color;font-feature-settings:'liga' 1\">A</p>").ConvertToPdfWithEvidence(options);

        Assert.Contains(result.Report.Warnings, warning => warning.Code == HtmlPdfDiagnosticCodes.FontOutlineBudgetApproximated);
    }

    private static byte[] ReadFont(string name) => File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", name));

    private static int CountPixels(byte[] pdf, Func<OfficeColor, bool> matches) {
        OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(PdfCore.PdfDocument.Load(pdf).Render.Drawing(1), 2D, OfficeColor.White);
        int count = 0;
        for (int y = 0; y < page.Height; y++)
            for (int x = 0; x < page.Width; x++) if (matches(page.GetPixel(x, y))) count++;
        return count;
    }

    private sealed class SwappingProvider(bool oneCluster) : IOfficeTextShapingProvider {
        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) => request.Text != "AB" ? null
            : new OfficeTextShapingResult(new[] { new OfficeShapedGlyph(3, "B", 1, 600), new OfficeShapedGlyph(2, "A", 0, 600) }, advanceAdjustments: null,
                logicalClusterStarts: oneCluster ? new[] { 0, 0 } : null);
    }

    [Theory]
    [InlineData("liga", "normal")]
    [InlineData("liga", "dark")]
    [InlineData("ss01", "normal")]
    [InlineData("ss01", "dark")]
    public void SubstitutedColorGlyphsRetainPalettePaintWithoutOutlines(string feature, string palette) {
        byte[] font = ManagedTextShapingTestAssets.CreateColorLigatureFont('f', 'i', feature);
        string html = "<p style=\"margin:0;font:32px ColorLigature;font-feature-settings:'"
            + feature + "' 1;font-palette:" + palette + "\">fi</p>";
        var options = new HtmlPdfExportOptions { MaxOutlinedTextPathCommands = 1 };
        options.Fonts.Add("ColorLigature", font);

        PdfCore.PdfDocumentConversionResult result = HtmlConversionDocument.Parse(html).ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        OfficeColor[] paints = DrawingTestTraversal.Elements(PdfCore.PdfDocument.Load(pdf).Render.Drawing(1))
            .OfType<OfficeDrawingShape>()
            .Select(shape => shape.Shape.FillColor ?? OfficeColor.Transparent).ToArray();

        Assert.Contains(palette == "dark" ? OfficeColor.Yellow : OfficeColor.Red, paints);
        Assert.Contains(palette == "dark" ? OfficeColor.FromRgb(0, 128, 0) : OfficeColor.Blue, paints);
        Assert.Equal("fi", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf)).ExtractText().Trim());
        Assert.DoesNotContain(result.Report.Warnings, warning => warning.Code == HtmlPdfDiagnosticCodes.FontProgramOutlined
            || warning.Code == HtmlPdfDiagnosticCodes.FontOutlineBudgetApproximated);
    }
}
