using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfRendererFidelityTests {
    private const string TextClipFonts = "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >> " +
        "/F2 << /Type /Font /Subtype /Type0 /BaseFont /Missing /Encoding /Identity-H /DescendantFonts [<< /Type /Font /Subtype /CIDFontType2 " +
        "/BaseFont /Missing /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 1000 >>] >> >>";

    // Paint seen through clipping text covers exactly what filling the same text covers.
    [Theory]
    [InlineData("1 0 0 rg 0 0 200 100 re f")]
    [InlineData("q 200 0 0 100 0 0 cm /Im Do Q")]
    [InlineData("/Fm Do")]
    [InlineData("/Multiply gs 1 0 0 rg 0 0 200 100 re f")]
    public void ClippingTextLimitsLaterPaintToItsGlyphsUntilTheRestore(string paint) {
        string resources = "<< " + TextClipFonts + " /XObject << /Im 5 0 R /Fm 6 0 R >> /ExtGState << /Multiply << /BM /Multiply >> >> >>";
        byte[] form = Encoding.ASCII.GetBytes("1 0 0 rg 0 0 200 100 re f");
        var objects = new List<(string, byte[])> {
            ("<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB /Length 3 >>", new byte[] { 255, 0, 0 }),
            ("<< /Type /XObject /Subtype /Form /BBox [0 0 200 100] /Length " + form.Length + " >>", form)
        };
        const string after = " 0 0 1 rg 180 0 20 100 re f";
        byte[] clipped = BuildPdf("q BT /F1 60 Tf 7 Tr 10 30 Td (Wg) Tj ( ) Tj (O) Tj ET " + paint + " Q" + after, resources, "0 0 200 100", objects: objects);
        byte[] filled = BuildPdf("q 1 0 0 rg BT /F1 60 Tf 10 30 Td (Wg O) Tj ET Q" + after, resources, "0 0 200 100", objects: objects);

        AssertPaintsTheSame(filled, clipped);
        string svg = Encoding.UTF8.GetString(PdfDocument.Load(clipped).ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg })[0].Bytes);
        Assert.Contains("<clipPath", svg, StringComparison.Ordinal);
    }

    // Mirrored glyphs wind the other way round, which must not cut the overlap out of the clip.
    [Fact]
    public void ClippingTextKeepsTheOverlapOfGlyphsThatWindInOppositeDirections() {
        const string text = "/F1 60 Tf 40 30 Td (O) Tj -1 0 0 1 100 30 Tm (O) Tj ET";
        string resources = "<< " + TextClipFonts + " >>";

        AssertPaintsTheSame(BuildPdf("1 0 0 rg BT " + text, resources, "0 0 200 100"),
            BuildPdf("BT 7 Tr " + text + " 1 0 0 rg 0 0 200 100 re f", resources, "0 0 200 100"));
    }

    private static void AssertPaintsTheSame(byte[] expectedPdf, byte[] actualPdf) {
        OfficeRasterImage actual = Render(actualPdf);
        OfficeRasterImage expected = Render(expectedPdf);

        Assert.InRange(CountPixels(expected, 0, 0, expected.Width, expected.Height, static color => color.R > 200 && color.G < 50), 500, 8000);
        for (int y = 0; y < expected.Height; y++) {
            for (int x = 0; x < expected.Width; x++) {
                OfficeColor want = expected.GetPixel(x, y), got = actual.GetPixel(x, y);
                Assert.True(Math.Abs(want.R - got.R) + Math.Abs(want.G - got.G) + Math.Abs(want.B - got.B) <= 120, $"{x},{y}: {want} {got}");
            }
        }
    }

    [Fact]
    public void ClippingTextWithoutInkLeavesTheClipUnchanged() {
        OfficeRasterImage image = Render(BuildPdf("BT /F1 60 Tf 7 Tr 10 30 Td (   ) Tj ET 1 0 0 rg 0 0 200 100 re f",
            "<< " + TextClipFonts + " >>", "0 0 200 100"));

        Assert.Equal(image.Width * image.Height, CountPixels(image, 0, 0, image.Width, image.Height, static color => color.R > 200 && color.G < 50));
    }

    [Theory]
    [InlineData("7 Tr <00050006> Tj")]
    // One glyph with an outline does not hide that the clip lacks the other.
    [InlineData("4 Tr /F1 40 Tf (A) Tj /F2 40 Tf <0005> Tj")]
    public void ClippingTextWithoutGlyphOutlinesFallsBackToItsFrameAndReportsIt(string text) {
        byte[] pdf = BuildPdf("BT /F2 40 Tf 20 30 Td " + text + " ET 1 0 0 rg 0 0 200 100 re f", "<< " + TextClipFonts + " >>", "0 0 200 100");

        OfficeImageExportResult result = PdfDocument.Load(pdf).ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Png })[0];

        Assert.Contains(result.Diagnostics, static diagnostic => diagnostic.Code == PdfRenderCapabilities.TextClippingId);
        OfficeRasterImage image = Render(pdf);
        int red = CountPixels(image, 0, 0, image.Width, image.Height, static color => color.R > 200 && color.G < 50);
        Assert.InRange(red, 65 * 40, 80 * 60);
    }

    // Both appearances open their clipping text at the same place of their own stream.
    [Fact]
    public void AnnotationClipKeepsItsGlyphsWhenAnotherAppearanceDrawsAGlyphNoFontNames() {
        string Appearance(string text) => "BT 7 Tr 10 30 Td " + text + " ET 1 0 0 rg 0 0 100 100 re f";
        byte[] Build(string second) => BuildPdf(string.Empty, "<< >>", "0 0 200 100", pageEntries: "/Annots [5 0 R 6 0 R]", objects: new List<(string, byte[])> {
            ("<< /Type /Annot /Subtype /Stamp /F 4 /Rect [0 0 100 100] /AP << /N 7 0 R >> >>", Array.Empty<byte>()),
            ("<< /Type /Annot /Subtype /Stamp /F 4 /Rect [100 0 200 100] /AP << /N 8 0 R >> >>", Array.Empty<byte>()),
            Form(Appearance("/F1 60 Tf (O) Tj")),
            Form(second)
        });
        (string, byte[]) Form(string content) => ("<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << " + TextClipFonts +
            " >> /Length " + content.Length + " >>", Encoding.ASCII.GetBytes(content));

        OfficeRasterImage expected = Render(Build("0 0 0 0 re f"));
        OfficeRasterImage actual = Render(Build(Appearance("/F1 60 Tf (O) Tj /F2 60 Tf <0005> Tj")));

        int width = expected.Width / 2;
        int glyph = CountPixels(expected, 0, 0, width, expected.Height, static color => color.R > 200 && color.G < 50);
        Assert.InRange(glyph, 300, 2500);
        Assert.Equal(glyph, CountPixels(actual, 0, 0, width, actual.Height, static color => color.R > 200 && color.G < 50));
    }

    // Image placements describe text clips by their frames.
    [Theory]
    [InlineData("", false)]
    [InlineData("/Encoding << /Differences [32 /A] >>", true)]
    public void SpaceCodeClipsAnImagePlacementOnlyWhenTheFontDrawsIt(string encoding, bool clips) {
        byte[] pdf = BuildPdf("BT /F1 60 Tf 7 Tr 10 30 Td ( ) Tj ET 200 0 0 100 0 0 cm /Im Do",
            "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica " + encoding + " >> >> /XObject << /Im 5 0 R >> >>", "0 0 200 100",
            objects: new List<(string, byte[])> {
                ("<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /BitsPerComponent 8 /ColorSpace /DeviceRGB /Length 3 >>", new byte[] { 255, 0, 0 })
            });

        PdfImagePlacement placement = Assert.Single(PdfReadDocument.Open(pdf).Pages[0].GetImagePlacements());

        Assert.Equal(clips, placement.Clip is not null);
    }
}
