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

        OfficeRasterImage actual = Render(clipped);
        OfficeRasterImage expected = Render(filled);

        Assert.InRange(CountPixels(expected, 0, 0, expected.Width, expected.Height, static color => color.R > 200 && color.G < 50), 500, 8000);
        for (int y = 0; y < expected.Height; y++) {
            for (int x = 0; x < expected.Width; x++) {
                OfficeColor want = expected.GetPixel(x, y), got = actual.GetPixel(x, y);
                Assert.True(Math.Abs(want.R - got.R) + Math.Abs(want.G - got.G) + Math.Abs(want.B - got.B) <= 120, $"{x},{y}: {want} {got}");
            }
        }
        string svg = Encoding.UTF8.GetString(PdfDocument.Load(clipped).ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg })[0].Bytes);
        Assert.Contains("<clipPath", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void ClippingTextWithoutInkLeavesTheClipUnchanged() {
        OfficeRasterImage image = Render(BuildPdf("BT /F1 60 Tf 7 Tr 10 30 Td (   ) Tj ET 1 0 0 rg 0 0 200 100 re f",
            "<< " + TextClipFonts + " >>", "0 0 200 100"));

        Assert.Equal(image.Width * image.Height, CountPixels(image, 0, 0, image.Width, image.Height, static color => color.R > 200 && color.G < 50));
    }

    [Fact]
    public void ClippingTextWithoutGlyphOutlinesFallsBackToItsFrameAndReportsIt() {
        byte[] pdf = BuildPdf("BT /F2 40 Tf 7 Tr 20 30 Td <00050006> Tj ET 1 0 0 rg 0 0 200 100 re f", "<< " + TextClipFonts + " >>", "0 0 200 100");

        OfficeImageExportResult result = PdfDocument.Load(pdf).ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Png })[0];

        Assert.Contains(result.Diagnostics, static diagnostic => diagnostic.Code == PdfRenderCapabilities.TextClippingId);
        OfficeRasterImage image = Render(pdf);
        int red = CountPixels(image, 0, 0, image.Width, image.Height, static color => color.R > 200 && color.G < 50);
        Assert.InRange(red, 80 * 40, 80 * 60);
    }
}
