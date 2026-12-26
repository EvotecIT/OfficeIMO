using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfPageImageRendererTests {
    [Fact]
    public void EmbeddedTrueTypeFontWithoutCharacterMapDrawsItsGlyphs() {
        byte[] program = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphOutlines('A', 'B');
        for (int record = 12; record < 12 + program[5] * 16; record += 16) {
            if (Encoding.ASCII.GetString(program, record, 4) == "cmap") program[record] = (byte)'x';
        }

        OfficeRasterImage raster = RenderReferencePage("BT /F1 20 Tf 20 100 Td <01> Tj 60 0 Td <02> Tj ET",
            "<< /Font << /F1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Font /Subtype /TrueType /BaseFont /NoMap /FirstChar 1 /LastChar 2 /Widths [500 500] /FontDescriptor 6 0 R >>\nendobj",
            "6 0 obj\n<< /Type /FontDescriptor /FontName /NoMap /Flags 4 /FontBBox [0 0 600 700] /Ascent 800 /Descent -200 /CapHeight 700 /ItalicAngle 0 /StemV 80 /FontFile2 7 0 R >>\nendobj",
            BuildStreamObject(7, "<< /Filter /ASCIIHexDecode", BitConverter.ToString(program).Replace("-", string.Empty) + ">"));

        // The first glyph is narrower than the second, so each code has to reach its own outline.
        Assert.Equal(OfficeColor.Black, raster.GetPixel(23, 90));
        Assert.Equal(OfficeColor.White, raster.GetPixel(29, 90));
        Assert.Equal(OfficeColor.Black, raster.GetPixel(89, 90));
    }

    [Fact]
    public void SpacedTextKeepsDeclaredPositionsAroundAnEnSpace() {
        const string cmap = "begincmap\n1 begincodespacerange\n<00> <FF>\nendcodespacerange\n3 beginbfchar\n<41> <0041>\n<42> <2002>\n<43> <0043>\nendbfchar\nendcmap";
        byte[] pdf = BuildSingleStreamPdf("BT /F1 20 Tf 10 Tc 20 100 Td (ABC) Tj ET", "<< /Font << /F1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Font /Subtype /TrueType /BaseFont /Arial /FirstChar 65 /LastChar 67 /Widths [600 500 700] /ToUnicode 6 0 R >>\nendobj",
            BuildStreamObject(6, "<<", cmap));

        OfficeDrawingText last = PdfPageImageRenderer.RenderPage(pdf).Elements.OfType<OfficeDrawingText>().Last();

        Assert.Equal("C", last.Text);
        Assert.Equal(20D + 12D + 10D + 10D + 10D, last.X, 3);
    }

    [Fact]
    public void NegativeFontSizeMatchesTheMirroredTextMatrix() {
        const string font = "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>";

        OfficeRasterImage negative = RenderReferencePage("BT /F1 -20 Tf -1 0 0 -1 20 100 Tm (F) Tj ET", font);
        OfficeRasterImage positive = RenderReferencePage("BT /F1 20 Tf 20 100 Td (F) Tj ET", font);

        Assert.Contains(OfficeColor.Black, ReferencePixels(positive));
        Assert.Equal(ReferencePixels(positive), ReferencePixels(negative));
    }

    [Fact]
    public void Type3GlyphDrawsTheDotsOfRoundLineCaps() {
        OfficeRasterImage raster = RenderReferencePage("BT /F1 10 Tf 20 100 Td (A) Tj ET", "<< /Font << /F1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 10 10] /FontMatrix [0.1 0 0 0.1 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [10] /Resources << >> >>\nendobj",
            BuildStreamObject(6, "<<", "10 0 0 0 10 10 d1 1 J 6 w 5 5 m 5 5 l S"));

        Assert.Equal(OfficeColor.Black, raster.GetPixel(25, 95));
        Assert.Equal(OfficeColor.White, raster.GetPixel(21, 91));
    }

    [Fact]
    public void ImageMaskIsPaintedWithAPatternFromAnArrayColorSpace() {
        // The left half of the mask paints; the pattern itself is blue.
        OfficeRasterImage raster = RenderReferencePage("/CS0 cs /P1 scn q 40 0 0 40 20 100 cm BI /W 8 /H 1 /IM true /BPC 1 /F /AHx ID 0F> EI Q",
            "<< /ColorSpace << /CS0 [/Pattern] >> /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>",
                "0 0 1 rg 0 0 10 10 re f"));

        Assert.Equal(OfficeColor.Blue, raster.GetPixel(30, 80));
        Assert.Equal(OfficeColor.White, raster.GetPixel(50, 80));
    }

    [Fact]
    public void LuminositySoftMaskAcceptsACalibratedGroupWithAShortBackdrop() {
        OfficeRasterImage raster = RenderReferencePage("/GS1 gs 1 0 0 rg 20 60 80 80 re f",
            "<< /ExtGState << /GS1 << /SMask << /S /Luminosity /G 5 0 R /BC [0] >> >> >> >>",
            BuildStreamObject(5, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Resources << >> /Group << /S /Transparency /CS [/CalRGB << /WhitePoint [0.9505 1 1.089] >>] >>",
                "1 1 1 rg 20 60 40 80 re f"));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(40, 100));
        Assert.Equal(OfficeColor.White, raster.GetPixel(80, 100));
    }

    [Fact]
    public void ManyShapesInsideOneComplexClipStayWithinTheUntrustedLimit() {
        // A clip of 1,500 teeth over the lower half of the page, shared by 1,000 shapes.
        var content = new StringBuilder("0 0 m 0 100 l ");
        for (int tooth = 0; tooth < 1500; tooth++) {
            content.Append(FormattableString.Invariant($"{tooth * 0.16 + 0.08:0.###} 99 l {tooth * 0.16 + 0.16:0.###} 100 l "));
        }
        content.Append("240 0 l h W n 0 0 1 rg ");
        for (int shape = 0; shape < 1000; shape++) content.Append(shape % 40 * 6).Append(' ').Append(shape / 40 * 8).Append(" 6 8 re f ");
        PdfDocument document = PdfDocument.Load(BuildSingleStreamPdf(content.ToString(), "<< >>"),
            new PdfLoadOptions { Limits = PdfLoadOptions.UntrustedDefaults.Limits });

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(document.Render.Drawing(1), background: OfficeColor.White);

        Assert.Equal(OfficeColor.Blue, raster.GetPixel(120, 150));
        Assert.Equal(OfficeColor.White, raster.GetPixel(120, 60));
    }

    [Fact]
    public void JpegCutInsideItsScanDrawsTheRowsThatArrived() {
        var source = new OfficeRasterImage(64, 64, OfficeColor.Red);
        byte[] jpeg = OfficeRasterImageEncoder.Encode(source, OfficeImageExportFormat.Jpeg);
        byte[] cut = jpeg.Take(jpeg.Length - 20).ToArray();

        OfficeRasterImage raster = RenderReferencePage("q 80 0 0 80 20 60 cm /Im1 Do Q", "<< /XObject << /Im1 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /XObject /Subtype /Image /Width 64 /Height 64 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter [/ASCIIHexDecode /DCTDecode]",
                BitConverter.ToString(cut).Replace("-", string.Empty) + ">"));

        OfficeColor top = raster.GetPixel(60, 65);
        Assert.True(top.R > 240 && top.G < 15 && top.B < 15, top.ToString());
    }

    private static OfficeRasterImage RenderReferencePage(string content, string resources, params string[] objects) =>
        OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(BuildSingleStreamPdf(content, resources, objects)), background: OfficeColor.White);

    private static OfficeColor[] ReferencePixels(OfficeRasterImage image) =>
        Enumerable.Range(0, image.Width * image.Height).Select(index => image.GetPixel(index % image.Width, index / image.Width)).ToArray();
}
