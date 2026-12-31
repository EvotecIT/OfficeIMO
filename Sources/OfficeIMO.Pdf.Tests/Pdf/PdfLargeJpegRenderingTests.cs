using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfLargeJpegRenderingTests {
    private const int Size = 600;

    [Fact]
    public void LargeNormalizedJpegIsDrawnAtEveryPlacement() {
        // Upright, clipped to a triangle and sheared.
        OfficeRasterImage page = Render(CreateJpeg(), "q 40 0 0 40 0 60 cm /Im Do Q q 60 60 m 100 60 l 60 100 l h W n 40 0 0 40 60 60 cm /Im Do Q " +
            "q 40 0 10 40 0 5 cm /Im Do Q", out _);
        foreach ((int x, int y) in new[] { (10, 20), (65, 30), (20, 75) }) {
            OfficeColor pixel = page.GetPixel(x, y);
            Assert.True(Math.Abs(pixel.R - 200) <= 3 && Math.Abs(pixel.G - 40) <= 3 && Math.Abs(pixel.B - 90) <= 3, $"{x},{y}: {pixel}");
        }
        Assert.Equal(OfficeColor.White, page.GetPixel(95, 5));
    }

    [Fact]
    public void DamagedLargeJpegLeavesTheRestOfThePage() {
        byte[] jpeg = CreateJpeg();
        OfficeRasterImage page = Render(jpeg.Take(jpeg.Length / 2).ToArray(), "0 0 1 rg 0 0 50 50 re f q 40 0 0 40 60 60 cm /Im Do Q",
            out IReadOnlyList<PdfRenderCapabilityDiagnostic> diagnostics);
        Assert.Equal(OfficeColor.FromRgb(0, 0, 255), page.GetPixel(20, 80));
        Assert.NotEmpty(diagnostics);
    }

    private static byte[] CreateJpeg() {
        var rgba = new byte[Size * Size * 4];
        for (int i = 0; i < rgba.Length; i += 4) (rgba[i], rgba[i + 1], rgba[i + 2], rgba[i + 3]) = (200, 40, 90, 255);
        return OfficeJpegWriter.WriteRgba(Size, Size, rgba, Size * 4, new OfficeJpegEncodeOptions { Quality = 95 });
    }

    private static OfficeRasterImage Render(byte[] jpeg, string content, out IReadOnlyList<PdfRenderCapabilityDiagnostic> diagnostics) {
        // One unit of the content is one pixel at the default resolution.
        content = "0.75 0 0 0.75 0 0 cm " + content;
        using var stream = new MemoryStream();
        void Write(string text) { byte[] bytes = Encoding.ASCII.GetBytes(text); stream.Write(bytes, 0, bytes.Length); }
        var offsets = new List<long>();
        void Object(string value, byte[]? data = null) {
            offsets.Add(stream.Position);
            Write(offsets.Count + " 0 obj\n" + value);
            if (data != null) { Write("\nstream\n"); stream.Write(data, 0, data.Length); Write("\nendstream"); }
            Write("\nendobj\n");
        }
        Write("%PDF-1.7\n");
        Object("<< /Type /Catalog /Pages 2 0 R >>");
        Object("<< /Type /Pages /Kids [3 0 R] /Count 1 >>");
        Object("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 75 75] /Resources << /XObject << /Im 4 0 R >> >> /Contents 5 0 R >>");
        Object("<< /Type /XObject /Subtype /Image /Width 600 /Height 600 /BitsPerComponent 8 /ColorSpace /DeviceRGB /Filter /DCTDecode " +
            "/DecodeParms << /ColorTransform 1 >> /Length " + jpeg.Length + " >>", jpeg);
        Object("<< /Length " + content.Length + " >>", Encoding.ASCII.GetBytes(content));
        long xref = stream.Position;
        Write("xref\n0 6\n0000000000 65535 f \n");
        foreach (long offset in offsets) Write(offset.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
        Write("trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n" + xref.ToString(CultureInfo.InvariantCulture) + "\n%%EOF\n");

        PdfPageRenderResult result = Assert.Single(PdfDocument.Load(stream.ToArray()).Render.Pages(
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Png }));
        diagnostics = result.CapabilityDiagnostics;
        Assert.True(OfficeRasterImageDecoder.TryDecode(result.Bytes!, out OfficeRasterImage? image));
        Assert.Equal((100, 100), (image!.Width, image.Height));
        return image;
    }
}
