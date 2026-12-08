using System.Text;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed class UrfAndPclmRasterWriterTests {
    [ExternalToolFact(ExternalTool.RasterToTiff)]
    public void CupsRasterReaderDecodesIdenticalUrfPixels() {
        // rastertotiff opens the stream with the CUPS raster reader, which recognizes Apple raster by its UNIRAST identifier.
        // It writes sRGB but not sGray, so the gray layout is covered by the header test and ippevepcl.
        {
            RasterPage page = PwgRasterWriterTests.Pattern(RasterColorSpace.Rgb8, 161, 300, seed: 4);
            string path = Path.Combine(Path.GetTempPath(), "officeimo-urf-" + Guid.NewGuid().ToString("N") + ".urf");
            try {
                File.WriteAllBytes(path, Write(page));
                (int exit, byte[] tiff, string error) = PwgRasterWriterTests.Run(ExternalTool.Path(ExternalTool.RasterToTiff), new[] { "1", "user", "title", "1", "", path }, null);
                Assert.True(exit == 0 && tiff.Length > 0, error);
                Assert.Equal(page.Pixels, PwgRasterWriterTests.UncompressedTiffSamples(tiff));
            } finally {
                File.Delete(path);
            }
        }
    }

    [ExternalToolFact(ExternalTool.IppEvePcl)]
    public void IppEvePclConverterAcceptsUrf() {
        byte[] urf = Write(PwgRasterWriterTests.Pattern(RasterColorSpace.Gray8, 600, 400, seed: 3), PwgRasterWriterTests.Pattern(RasterColorSpace.Rgb8, 600, 400, seed: 8));
        string path = Path.Combine(Path.GetTempPath(), "officeimo-urf-" + Guid.NewGuid().ToString("N") + ".urf");
        try {
            File.WriteAllBytes(path, urf);
            (int exit, byte[] output, string error) = PwgRasterWriterTests.Run(ExternalTool.Path(ExternalTool.IppEvePcl), new[] { path },
                new Dictionary<string, string> { ["CONTENT_TYPE"] = "image/urf" });
            Assert.True(exit == 0, error);
            Assert.True(output.Length > 1000);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void UrfHeadersCarryPageCountDuplexAndQuality() {
        var page = new RasterPage(2, 1, 300, 300, RasterColorSpace.Rgb8, new byte[6]) { Duplex = true, Tumble = true, PrintQuality = 5 };
        byte[] urf = Write(page, page);

        Assert.Equal("UNIRAST\0", Encoding.ASCII.GetString(urf, 0, 8));
        Assert.Equal(2, BigEndian(urf, 8));
        Assert.Equal(new byte[] { 24, 1, 2, 5 }, urf.Skip(12).Take(4));
        Assert.Equal((2, 1, 300), (BigEndian(urf, 24), BigEndian(urf, 28), BigEndian(urf, 32)));
    }

    [Fact]
    public void PclmPagesAreStripImagesThatThePdfReaderLoadsAtThePaperSize() {
        RasterPage first = PwgRasterWriterTests.Pattern(RasterColorSpace.Rgb8, 300, 70, seed: 1);
        RasterPage second = PwgRasterWriterTests.Pattern(RasterColorSpace.Gray8, 150, 33, seed: 2);
        using var output = new MemoryStream();
        var writer = new PclmRasterWriter(output, stripHeight: 16);
        writer.WritePage(first);
        writer.WritePage(second);
        writer.Finish();
        byte[] pclm = output.ToArray();

        Assert.StartsWith("%PDF-1.7\n", Encoding.ASCII.GetString(pclm, 0, 9));
        Assert.Contains("%PCLm 1.0", Encoding.ASCII.GetString(pclm, 0, 40));
        using PdfDocument document = PdfDocument.Load(pclm);
        IReadOnlyList<PdfPageLayoutInfo> pages = document.GetPrintablePageLayouts();
        Assert.Equal(2, pages.Count);
        // 300 x 70 pixels at 300 dpi is 72 x 16.8 points.
        Assert.Equal((72D, 16.8D), (Math.Round(pages[0].Width, 2), Math.Round(pages[0].Height, 2)));
        Assert.Equal((36D, 7.92D), (Math.Round(pages[1].Width, 2), Math.Round(pages[1].Height, 2)));
        // Five strips cover 70 rows: four of 16 and one of 6, each the original rows.
        Assert.Equal(first.Pixels, StripPixels(pclm, "/DeviceRGB", 5));
    }

    private static byte[] Write(params RasterPage[] pages) {
        using var output = new MemoryStream();
        var writer = new UrfRasterWriter(output, pages.Length);
        foreach (RasterPage page in pages) writer.WritePage(page);
        return output.ToArray();
    }

    /// <summary>Inflates the first <paramref name="count"/> image streams of the given color space, in file order.</summary>
    private static byte[] StripPixels(byte[] pdf, string colorSpace, int count) {
        string text = Encoding.Latin1.GetString(pdf);
        using var pixels = new MemoryStream();
        int at = 0;
        for (int strip = 0; strip < count; strip++) {
            at = text.IndexOf("/ColorSpace " + colorSpace, at, StringComparison.Ordinal);
            int lengthAt = text.IndexOf("/Length ", at, StringComparison.Ordinal) + 8;
            int length = int.Parse(text.Substring(lengthAt, text.IndexOf('>', lengthAt) - lengthAt));
            int data = text.IndexOf("stream\n", lengthAt, StringComparison.Ordinal) + 7;
            using var zlib = new System.IO.Compression.ZLibStream(new MemoryStream(pdf, data, length), System.IO.Compression.CompressionMode.Decompress);
            zlib.CopyTo(pixels);
            at = data + length;
        }
        return pixels.ToArray();
    }

    private static int BigEndian(byte[] data, int offset) => (data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3];
}
