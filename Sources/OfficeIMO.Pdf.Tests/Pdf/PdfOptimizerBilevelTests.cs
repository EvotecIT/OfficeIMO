using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Filters;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfOptimizerBilevelTests {
    private const int Width = 403;
    private const int Height = 300;

    [Theory]
    [InlineData("/ColorSpace /DeviceGray /BitsPerComponent 1", false)]
    [InlineData("/ColorSpace /DeviceGray /BitsPerComponent 1 /Decode [1 0]", true)]
    [InlineData("/ImageMask true /BitsPerComponent 1", true)]
    [InlineData("/ColorSpace [/Indexed /DeviceRGB 1 <FF8000002060>] /BitsPerComponent 1", false)]
    public void OneBitImagesGetSmallerAndKeepEveryPixel(string format, bool fax) {
        byte[] samples = Letters();
        // Scanners store fax pages with black as one, so the same samples come out inverted.
        byte[] stored = fax ? OfficeFaxEncoder.EncodeGroup4(Invert(samples), Width, Height, default) : samples;
        string filter = fax ? " /Filter /CCITTFaxDecode /DecodeParms << /K -1 /BlackIs1 true /Columns " + Width + " /Rows " + Height + " >>" : "";
        byte[] source = Build(format + filter, stored);

        PdfOptimizationActionResult result = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions());
        PdfOptimizationActionResult withoutJbig2 = PdfDocument.Load(source).Optimization.Apply(new PdfOptimizationOptions { UseJbig2 = false });

        (PdfDictionary dictionary, byte[] pixels) = ReadImage(result.Bytes);
        Assert.Equal("JBIG2Decode", ((PdfName)dictionary.Items["Filter"]).Name);
        Assert.Equal(samples, pixels);
        Assert.Equal(format.Contains("/Decode"), dictionary.Items.ContainsKey("Decode"));
        Assert.True(result.OptimizedLengthBytes < withoutJbig2.OptimizedLengthBytes && withoutJbig2.OptimizedLengthBytes <= source.Length);
        Assert.Null(result.ImageDpi);
        Assert.DoesNotContain("/JBIG2Decode", PdfEncoding.Latin1GetString(withoutJbig2.Bytes), StringComparison.Ordinal);
        Assert.Equal(samples, ReadImage(withoutJbig2.Bytes).Pixels);
    }

    [Fact]
    public void PdfXFilesAndImagesThatWouldGrowDoNotGetJbig2() {
        const string gray = "/ColorSpace /DeviceGray /BitsPerComponent 1";
        byte[] printFile = Build(gray, Letters(), "/GTS_PDFXVersion (PDF/X-1a:2003)");
        var random = new Random(3);
        var noise = new byte[(Width + 7) / 8 * Height];
        random.NextBytes(noise);

        PdfOptimizationActionResult print = PdfDocument.Load(printFile).Optimization.Apply(new PdfOptimizationOptions());
        PdfOptimizationActionResult noisy = PdfDocument.Load(Build(gray, noise)).Optimization.Apply(new PdfOptimizationOptions());

        Assert.Equal("CCITTFaxDecode", ((PdfName)ReadImage(print.Bytes).Dictionary.Items["Filter"]).Name);
        Assert.False(ReadImage(noisy.Bytes).Dictionary.Items.ContainsKey("Filter"));
        Assert.Contains(noisy.SkippedActions, action => action.Kind == "RecompressImage" && action.Reason == "NotSmaller");
    }

    [Fact]
    public void Group4KeepsWideRowsThatChangeAtEveryPixel() {
        const int width = 20_000;
        byte[] rows = Enumerable.Range(0, width / 8 * 3).Select(static index => (byte)(index < width / 8 ? 0xAA : index % 7 == 0 ? 0x5A : 0xFF)).ToArray();

        byte[] encoded = OfficeFaxEncoder.EncodeGroup4(rows, width, 3, default);

        Assert.Equal(rows, OfficeFaxDecoder.Decode(encoded, width, 3, -1, false, false, false, true, rows.Length, default));
    }

    [Fact]
    public void ArithmeticCoderWritesTheSequenceOfTheStandard() {
        // ITU-T T.88 Annex H.2: 256 decisions coded with one context.
        byte[] input = Hex("00020051000000C00352872AAAAAAAAA82C02000FCD79EF6BF7FED904F46A3BF");
        var encoder = new Jbig2Encoder.ArithmeticEncoder();
        var contexts = new byte[1];

        foreach (byte value in input) {
            for (int bit = 7; bit >= 0; bit--) encoder.Encode(contexts, 0, value >> bit & 1);
        }

        Assert.Equal(Hex("84C73BFCE1A1430402200000410DBB86F4317FFF88FF37471ADB6ADFFFAC"), encoder.Finish());
    }

    /// <summary>Curved shapes that never repeat, as scanned letters do not. The unused bits at the end of each row are zero.</summary>
    private static byte[] Letters() {
        int stride = (Width + 7) / 8;
        var samples = new byte[stride * Height];
        for (int y = 0; y < Height; y++) {
            for (int x = 0; x < Width; x++) {
                if (Math.Sin(x / 7.3D + Math.Sin(y / 23D) * 3D) + Math.Sin(y / 9.1D + Math.Sin(x / 31D) * 2D) < 0.6D) samples[y * stride + x / 8] |= (byte)(0x80 >> x % 8);
            }
        }
        return samples;
    }

    private static byte[] Invert(byte[] samples) => samples.Select(static value => (byte)~value).ToArray();

    private static byte[] Hex(string text) => Enumerable.Range(0, text.Length / 2).Select(index => Convert.ToByte(text.Substring(index * 2, 2), 16)).ToArray();

    private static (PdfDictionary Dictionary, byte[] Pixels) ReadImage(byte[] pdf) {
        var (objects, _) = PdfSyntax.ParseObjects(pdf);
        PdfStream image = objects.Values.Select(static item => item.Value).OfType<PdfStream>().Single(static stream => stream.Dictionary.Items.ContainsKey("Width"));
        Assert.Equal((Width, Height), ((int)((PdfNumber)image.Dictionary.Items["Width"]).Value, (int)((PdfNumber)image.Dictionary.Items["Height"]).Value));
        Assert.True(PdfImageStreamDecoder.TryDecode(image, objects, out byte[] pixels));
        // Bits after the last pixel of a row carry no picture.
        int stride = (Width + 7) / 8;
        for (int row = 1; row <= Height; row++) pixels[row * stride - 1] &= unchecked((byte)(0xFF << (stride * 8 - Width)));
        return (image.Dictionary, pixels);
    }

    private static byte[] Build(string format, byte[] data, string info = "") {
        using var output = new MemoryStream();
        var offsets = new List<long>();
        byte[] content = Encoding.ASCII.GetBytes("0.8 0 0.3 rg q 200 0 0 150 0 0 cm /Im1 Do Q");
        Write("%PDF-1.4\n");
        Object("<< /Type /Catalog /Pages 2 0 R >>");
        Object("<< /Type /Pages /Count 1 /Kids [3 0 R] >>");
        Object("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 150] /Contents 4 0 R /Resources << /XObject << /Im1 5 0 R >> >> >>");
        Object("<< /Length " + content.Length + " >>", content);
        Object("<< /Type /XObject /Subtype /Image /Width " + Width + " /Height " + Height + " " + format + " /Length " + data.Length + " >>", data);
        Object("<< /Title (Scan) " + info + " >>");
        long xref = output.Position;
        Write("xref\n0 7\n0000000000 65535 f \n" + string.Concat(offsets.Select(offset => offset.ToString("0000000000") + " 00000 n \n")));
        Write("trailer\n<< /Size 7 /Root 1 0 R /Info 6 0 R >>\nstartxref\n" + xref + "\n%%EOF\n");
        return output.ToArray();

        void Write(string text) {
            byte[] bytes = Encoding.ASCII.GetBytes(text);
            output.Write(bytes, 0, bytes.Length);
        }

        void Object(string dictionary, byte[]? stream = null) {
            offsets.Add(output.Position);
            Write(offsets.Count + " 0 obj\n" + dictionary + "\n");
            if (stream != null) {
                Write("stream\n");
                output.Write(stream, 0, stream.Length);
                Write("\nendstream\n");
            }
            Write("endobj\n");
        }
    }
}
