#if NET10_0_OR_GREATER
using System.Runtime.InteropServices;
using Meziantou.Framework.Imaging;
using Meziantou.Framework.Imaging.Formats;

namespace OfficeIMO.Drawing.Benchmarks.Comparisons;

/// <summary>
/// Meziantou.Framework.Imaging lanes for the image comparisons. The package targets net10.0 and later. Every lane uses
/// the library's documented defaults unless a setting has to match the work the other engines do.
/// </summary>
internal static class MeziantouImageComparisonAdapters {
    // The default effort, 5, compresses at zlib level 6, which SkiaSharp and OfficeIMO's optimal setting use.
    private static readonly PngEncoder Png = new();

    // OfficeIMO and OneImage write LZW with the horizontal predictor, which this encoder leaves off by default.
    private static readonly TiffEncoder TiffLzw = new() {
        Compression = TiffCompression.Lzw,
        Predictor = TiffPredictor.HorizontalDifferencing
    };

    private static readonly WebPEncoder WebpLossless = new() { Compression = WebPCompression.Lossless };

    internal static byte[] DecodeRgba(byte[] encoded) {
        using Image<Rgba32> image = Image.Load<Rgba32>(encoded);
        return CopyPixels(image);
    }

    internal static Image<Rgba32> CreateImage(byte[] rgba, int width, int height) =>
        Image.ImportPixelBytes<Rgba32>(rgba, width, height);

    internal static byte[] EncodePng(Image<Rgba32> image) => Save(image, Png);

    internal static byte[] EncodeTiffLzw(Image<Rgba32> image) => Save(image, TiffLzw);

    internal static byte[] EncodeWebpLossless(Image<Rgba32> image) => Save(image, WebpLossless);

    /// <summary>
    /// Resizes over the caller's pixels without copying them first; the resize replaces the image's pixels and leaves
    /// the wrapped memory unchanged. Filtering runs on the stored sRGB values like the other lanes.
    /// </summary>
    internal static byte[] ResizeRgba(byte[] rgba, int sourceWidth, int sourceHeight, int width, int height) {
        using Image<Rgba32> image = Image.WrapMemory<Rgba32>(rgba.AsMemory(), sourceWidth, sourceHeight);
        image.Resize(new ResizeOptions(width, height) {
            Mode = ResizeMode.Stretch,
            Filter = ResamplingFilter.Bilinear,
            WorkingSpace = ResizeWorkingSpace.Encoded
        });
        return CopyPixels(image);
    }

    private static byte[] CopyPixels(Image<Rgba32> image) {
        var rgba = new byte[checked(image.Width * image.Height * 4)];
        image.Frames[0].CopyPixelDataTo(MemoryMarshal.Cast<byte, Rgba32>(rgba.AsSpan()));
        return rgba;
    }

    private static byte[] Save(Image<Rgba32> image, ImageEncoder encoder) {
        using var output = new MemoryStream();
        image.Save(output, encoder);
        return output.ToArray();
    }
}
#endif
