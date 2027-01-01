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

    [Theory]
    [InlineData(" \r", 0)]
    [InlineData(" \r\n", 0)]
    [InlineData(" \r\n", 1)]
    public void CrossReferenceEntriesMayEndInASpaceAndAReturn(string ending, int firstNumber) {
        // The file ends with a second page object that the table does not name, so only the table tells which one counts.
        var pdf = new StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        foreach (string body in new[] {
            "<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 100] >>" }) {
            offsets.Add(pdf.Length);
            pdf.Append(offsets.Count).Append(" 0 obj\n").Append(body).Append("\nendobj\n");
        }
        pdf.Append("3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 50 50] >>\nendobj\n");
        int table = pdf.Length;
        pdf.Append("xref\n").Append(firstNumber).Append(" 4\n0000000000 65535 f").Append(ending);
        foreach (int offset in offsets) pdf.Append(offset.ToString("D10", System.Globalization.CultureInfo.InvariantCulture)).Append(" 00000 n").Append(ending);
        pdf.Append("trailer\n<< /Size 4 /Root 1 0 R >>\nstartxref\n").Append(table).Append("\n%%EOF\n");

        PdfReadPage page = Assert.Single(PdfReadDocument.Open(Encoding.ASCII.GetBytes(pdf.ToString())).Pages);

        Assert.Equal(300D, page.GetVisualPageSize().Width);
    }

    [Fact]
    public void CommentThatNamesTheObjectEndDoesNotEndTheObject() {
        string pdf = "%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R % 7endobj\n/MediaBox [0 0 300 100] >>\nendobj\ntrailer\n<< /Size 4 /Root 1 0 R >>\n%%EOF\n";

        PdfReadPage page = Assert.Single(PdfReadDocument.Open(Encoding.ASCII.GetBytes(pdf)).Pages);

        Assert.Equal(300D, page.GetVisualPageSize().Width);
    }

    [Fact]
    public void UpdateThatFreesObjectOneKeepsTheObjectsAfterIt() {
        var pdf = new StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        foreach (string body in new[] { "(unused)", "<< /Type /Catalog /Pages 3 0 R >>", "<< /Type /Pages /Kids [4 0 R] /Count 1 >>", "<< /Type /Page /Parent 3 0 R /MediaBox [0 0 300 100] >>" }) {
            offsets.Add(pdf.Length);
            pdf.Append(offsets.Count).Append(" 0 obj\n").Append(body).Append("\nendobj\n");
        }
        string Entry(int number) => offsets[number - 1].ToString("D10", System.Globalization.CultureInfo.InvariantCulture) + " 00000 n \n";
        int first = pdf.Length;
        pdf.Append("xref\n0 5\n0000000000 65535 f \n").Append(Entry(1)).Append(Entry(2)).Append(Entry(3)).Append(Entry(4))
            .Append("trailer\n<< /Size 6 /Root 2 0 R >>\nstartxref\n").Append(first).Append("\n%%EOF\n");
        int second = pdf.Length;
        // The free entry after the live ones would remove the page if the table were read one number too low.
        pdf.Append("xref\n1 5\n0000000000 65535 f \n").Append(Entry(2)).Append(Entry(3)).Append(Entry(4)).Append("0000000000 65535 f \n")
            .Append("trailer\n<< /Size 6 /Root 2 0 R /Prev ").Append(first).Append(" >>\nstartxref\n").Append(second).Append("\n%%EOF\n");

        PdfReadPage page = Assert.Single(PdfReadDocument.Open(Encoding.ASCII.GetBytes(pdf.ToString())).Pages);

        Assert.Equal(300D, page.GetVisualPageSize().Width);
    }

    [Fact]
    public void NegativeFontSizeMatchesTheMirroredTextMatrix() {
        const string font = "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>";

        OfficeRasterImage negative = RenderReferencePage("BT /F1 -20 Tf -1 0 0 -1 20 100 Tm (F) Tj ET", font);
        OfficeRasterImage positive = RenderReferencePage("BT /F1 20 Tf 20 100 Td (F) Tj ET", font);

        Assert.Contains(ReferencePixels(positive), pixel => pixel != OfficeColor.White);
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

    private const string Type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 10 10] /FontMatrix [0.1 0 0 0.1 0 0] /CharProcs << /A 6 0 R >> " +
        "/Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [10] /Resources << /Font << /F2 7 0 R >> >> >>\nendobj";

    // Objects 7 to 9: an embedded font whose X is a filled box.
    private static string InnerFont() =>
        "7 0 obj\n<< /Type /Font /Subtype /TrueType /BaseFont /Inner /FirstChar 88 /LastChar 88 /Widths [500] /FontDescriptor 8 0 R /Encoding /WinAnsiEncoding >>\nendobj\n" +
        "8 0 obj\n<< /Type /FontDescriptor /FontName /Inner /Flags 32 /FontBBox [0 0 600 700] /Ascent 800 /Descent -200 /CapHeight 700 /ItalicAngle 0 /StemV 80 /FontFile2 9 0 R >>\nendobj\n" +
        BuildStreamObject(9, "<< /Filter /ASCIIHexDecode", BitConverter.ToString(ManagedTextShapingTestAssets.CreateFont('X')).Replace("-", string.Empty) + ">");

    [Fact]
    public void Type3ShapeKeepsThePaintAfterACommentBetweenColourOperands() {
        OfficeRasterImage raster = RenderReferencePage("BT /F1 10 Tf 20 100 Td (A) Tj ET", "<< /Font << /F1 5 0 R >> >>", Type3Font,
            BuildStreamObject(6, "<<", "10 0 0 0 10 10 d1 1 %note\n0 0 rg 0 0 10 10 re f"), "7 0 obj\nnull\nendobj");

        Assert.Equal(OfficeColor.Black, raster.GetPixel(25, 95));
    }

    [Fact]
    public void Type3GlyphMadeOfTextInheritsTheColourOfTheRun() {
        OfficeRasterImage raster = RenderReferencePage("1 0 0 rg BT /F1 20 Tf 20 100 Td (A) Tj ET", "<< /Font << /F1 5 0 R >> >>", Type3Font,
            BuildStreamObject(6, "<<", "10 0 d0 BT /F2 10 Tf (X) Tj ET"), InnerFont());

        Assert.Contains(OfficeColor.Red, ReferencePixels(raster));
        Assert.DoesNotContain(OfficeColor.Black, ReferencePixels(raster));
    }

    [Fact]
    public void Type3RunsThatShareAGlyphKeepTheirOwnPaintSizeAndFontBox() {
        string Font(int id, string box) => id + " 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox " + box + " /FontMatrix [0.1 0 0 0.1 0 0] /CharProcs << /A 6 0 R >> " +
            "/Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [10] /Resources 11 0 R >>\nendobj";
        OfficeColor[] Draw(params string[] runs) => ReferencePixels(RenderReferencePage(string.Join(" ", runs), "<< /Font << /F1 5 0 R /F3 10 0 R >> >>",
            Font(5, "[0 0 10 10]"), BuildStreamObject(6, "<<", "10 0 d0 BT /F2 10 Tf (X) Tj ET"), InnerFont(),
            Font(10, "[0 0 10 3]"), "11 0 obj\n<< /Font << /F2 7 0 R >> >>\nendobj")).ToArray();
        string[] runs = {
            "BT 1 0 0 rg /F1 20 Tf 20 20 Td (A) Tj ET", "BT 0 0 1 rg /F1 20 Tf 20 50 Td (A) Tj ET", "BT 1 0 0 rg /F3 20 Tf 20 80 Td (A) Tj ET",
            "BT 1 0 0 rg /F1 30 Tf 20 110 Td (A) Tj ET", "BT 1 0 0 rg /F1 20 Tf 20 150 Td (A) Tj ET"
        };

        OfficeColor[][] alone = runs.Select(run => Draw(run)).ToArray();
        OfficeColor[] together = Draw(runs);

        Assert.All(alone, page => Assert.Contains(page, pixel => pixel != OfficeColor.White));
        Assert.Equal(together.Select((_, index) => alone.Select(page => page[index])
            .Where(pixel => pixel != OfficeColor.White).DefaultIfEmpty(OfficeColor.White).First()), together);
    }

    [Fact]
    public void FontsOfADocumentDoNotReachTheNextOne() {
        // The pattern has no resources of its own and its text takes its font from a graphics state of the page.
        OfficeColor[] Draw() => ReferencePixels(RenderReferencePage("/Pattern cs /P1 scn 20 20 100 100 re f",
            "<< /ExtGState << /G1 << /Font [7 0 R 20] >> >> /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 20 20] /XStep 20 /YStep 20", "/G1 gs BT (X) Tj ET"),
            "6 0 obj\nnull\nendobj", InnerFont()));

        OfficeColor[] first = Draw(), second = Draw();

        Assert.Contains(OfficeColor.Black, first);
        Assert.Equal(first, second);
        PdfFontResourceSet unused = new PdfFontResourceCache().GetOrCreate(null, new Dictionary<int, PdfIndirectObject>());
        Assert.Empty(unused.Fonts);
        Assert.Empty(unused.Decoders);
        Assert.Empty(unused.WidthProviders);
    }

    [Fact]
    public void PatternFilledTextKeepsItsSolidOutline() {
        OfficeRasterImage raster = RenderReferencePage("/Pattern cs /P1 scn 1 0 0 RG 3 w BT 2 Tr /F1 60 Tf 40 80 Td (X) Tj ET",
            "<< /Font << /F1 7 0 R >> /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>",
                "0 0 1 rg 0 0 10 10 re f"), "6 0 obj\nnull\nendobj", InnerFont());

        Assert.Contains(OfficeColor.Blue, ReferencePixels(raster));
        Assert.Contains(OfficeColor.Red, ReferencePixels(raster));
    }

    [Fact]
    public void PatternFillsInsideOneComplexClipAllPaint() {
        var content = new StringBuilder("0 0 m 0 100 l ");
        for (int tooth = 0; tooth < 1500; tooth++) {
            content.Append(FormattableString.Invariant($"{tooth * 0.16 + 0.08:0.###} 99 l {tooth * 0.16 + 0.16:0.###} 100 l "));
        }
        content.Append("240 0 l h W n /Pattern cs /P1 scn 0 0 120 200 re f 120 0 120 200 re f");
        OfficeRasterImage raster = RenderReferencePage(content.ToString(), "<< /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 1 1] /XStep 1 /YStep 1 /Resources << >>",
                "0 0 1 rg 0 0 1 1 re f"));

        Assert.Equal(OfficeColor.Blue, raster.GetPixel(60, 150));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(180, 150));
        Assert.Equal(OfficeColor.White, raster.GetPixel(60, 50));
    }

    [Fact]
    public void FunctionShadingsUnderAComplexClipOnlyCountTheirVisiblePart() {
        var content = new StringBuilder("100 100 m 100 104 l ");
        for (int tooth = 0; tooth < 550; tooth++) {
            content.Append(FormattableString.Invariant($"{100 + tooth * 0.007 + 0.003:0.####} 103.5 l {100 + tooth * 0.007 + 0.007:0.####} 104 l "));
        }
        content.Append("104 100 l h W n ");
        content.Append("/Pattern cs /P1 scn 0 0 240 200 re f 0 0 240 200 re f");
        byte[] pdf = BuildSingleStreamPdf(content.ToString(),
            "<< /Pattern << /P1 << /PatternType 2 /Shading << /ShadingType 1 /ColorSpace /DeviceGray /Domain [0 240 0 200] /Function 5 0 R >> >> >> >>",
            BuildStreamObject(5, "<< /FunctionType 4 /Domain [0 240 0 200] /Range [0 1]", "{ pop pop 0 }"));

        // One page holds 48,000 pixels, the clip 16.
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(
            PdfReadDocument.Open(pdf).Pages[0].ToDrawing(CancellationToken.None, maximumFunctionPixels: 10_000), background: OfficeColor.White);

        Assert.Equal(OfficeColor.Black, raster.GetPixel(102, 98));
        Assert.Equal(OfficeColor.White, raster.GetPixel(120, 98));
    }

    [Theory]
    [InlineData("true", 128)]
    [InlineData("false", 64)]
    public void SoftMaskKnockoutGroupDoesNotAddUpItsElements(string knockout, int expected) {
        OfficeRasterImage raster = RenderReferencePage("/GS1 gs 0 g 20 60 80 80 re f",
            "<< /ExtGState << /GS1 << /SMask << /S /Alpha /G 5 0 R >> >> >> >>",
            BuildStreamObject(5, $"<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Resources << /ExtGState << /H << /ca 0.5 >> >> >> /Group << /S /Transparency /K {knockout} >>",
                "/H gs 20 60 80 80 re f 20 60 80 80 re f"));

        Assert.InRange(raster.GetPixel(60, 100).R, expected - 2, expected + 2);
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

    [Theory]
    [InlineData("(", ")", 160)]
    [InlineData("(", ")", 2000)]
    [InlineData("<", ">", 160)]
    [InlineData("(q EI Q ", ")", 160)]
    public void InlineImageMayBeFollowedByALongString(string open, string close, int length) {
        OfficeRasterImage raster = RenderReferencePage(
            "0 0 1 rg q 40 0 0 40 20 100 cm BI /W 1 /H 1 /CS /G /BPC 8 /F /AHx ID 40> EI /Span << /ActualText " + open + new string('0', length) + close +
            " >> BDC Q 100 100 40 40 re f EMC", "<< >>");

        Assert.Equal(OfficeColor.FromRgb(64, 64, 64), raster.GetPixel(30, 80));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(120, 80));
    }

    [Fact]
    public void InlineImageDataMayHoldAnEndMarkerBeforeAnUnclosedString() {
        // The first EI belongs to the ASCII85 data, and no parenthesis closes after it.
        OfficeRasterImage raster = RenderReferencePage(
            "0 0 1 rg q 40 0 0 40 20 100 cm BI /W 1 /H 1 /CS /G /BPC 8 /F /A85 ID 5l EI (~> EI Q 100 100 40 40 re f", "<< >>");

        Assert.Equal(OfficeColor.FromRgb(64, 64, 64), raster.GetPixel(30, 80));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(120, 80));
    }

    [Fact]
    public void InlineImageMayBeFollowedByManySpaces() {
        OfficeRasterImage raster = RenderReferencePage(
            "0 0 1 rg q 40 0 0 40 20 100 cm BI /W 1 /H 1 /CS /G /BPC 8 /F /AHx ID 40> EI" + new string(' ', 500) + "0.000 0.000 0.000 rg Q 100 100 40 40 re f", "<< >>");

        Assert.Equal(OfficeColor.FromRgb(64, 64, 64), raster.GetPixel(30, 80));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(120, 80));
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

    [Fact]
    public void InvertedJpegSoftMaskLooksTheSameEachTimeItIsRead() {
        // A black mask with an inverted Decode array leaves the red image opaque.
        Encoding latin1 = Encoding.GetEncoding("ISO-8859-1");
        string mask = latin1.GetString(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(8, 8, OfficeColor.Black), OfficeImageExportFormat.Jpeg));
        string image = string.Concat(Enumerable.Repeat("FF0000", 64)) + ">";
        const string content = "q 80 0 0 80 20 60 cm /Im1 Do Q";
        string pdf = "%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 200] /Contents 4 0 R /Resources << /XObject << /Im1 5 0 R >> >> >>\nendobj\n" +
            $"4 0 obj\n<< /Length {content.Length} >>\nstream\n{content}\nendstream\nendobj\n" +
            $"5 0 obj\n<< /Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /ASCIIHexDecode /SMask 6 0 R /Length {image.Length} >>\nstream\n{image}\nendstream\nendobj\n" +
            $"6 0 obj\n<< /Type /XObject /Subtype /Image /Width 8 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8 /Decode [1 0] /Filter /DCTDecode /Length {mask.Length} >>\nstream\n{mask}\nendstream\nendobj\n" +
            "trailer\n<< /Size 7 /Root 1 0 R >>\n%%EOF\n";
        PdfReadPage page = PdfReadDocument.Open(latin1.GetBytes(pdf)).Pages[0];

        for (int read = 0; read < 3; read++) {
            OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(page.ToDrawing(CancellationToken.None), background: OfficeColor.White);
            Assert.Equal(OfficeColor.Red, raster.GetPixel(60, 100));
        }
    }

    private static OfficeRasterImage RenderReferencePage(string content, string resources, params string[] objects) =>
        OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(BuildSingleStreamPdf(content, resources, objects)), background: OfficeColor.White);

    private static OfficeColor[] ReferencePixels(OfficeRasterImage image) =>
        Enumerable.Range(0, image.Width * image.Height).Select(index => image.GetPixel(index % image.Width, index / image.Width)).ToArray();
}
