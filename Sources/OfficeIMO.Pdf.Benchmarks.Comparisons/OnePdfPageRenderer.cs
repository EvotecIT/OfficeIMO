#if NET10_0_OR_GREATER
using System.Buffers;
using OneImage;
using OneImage.Pdf;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// Page rendering through OneImage.Pdf, which draws OnePDF's pages with OneImage. The package targets net10.0 only.
/// </summary>
internal static class OnePdfPageRenderer {
    /// <summary>Renders the first <paramref name="count"/> pages to PNG at 72 DPI times <paramref name="scale"/>, with the default encoder.</summary>
    internal static byte[][] RenderPng(byte[] pdf, int count, double scale) {
        var format = new PdfFormat(new PdfRenderOptions { Dpi = 72D * scale, PageCount = count });
        Image document = Image.Load(pdf, new LoadOptions { Configuration = new ImageConfiguration().Add(format) });
        var pages = new byte[count][];
        for (int page = 0; page < count; page++) {
            var output = new ArrayBufferWriter<byte>();
            document.Frames[page].ToImage().Save(output, PngFormat.Instance);
            pages[page] = output.WrittenSpan.ToArray();
        }

        return pages;
    }
}
#endif
