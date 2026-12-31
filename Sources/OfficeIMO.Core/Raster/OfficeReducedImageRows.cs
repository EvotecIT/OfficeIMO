namespace OfficeIMO.Drawing;

/// <summary>
/// Averages the RGBA rows of a picture into blocks while they are decoded, so only the reduced picture is kept. With a color
/// profile the rows are converted to sRGB first: averages of the stored values differ from the picture that the profile describes.
/// </summary>
internal sealed class OfficeReducedImageRows {
    private readonly int _width, _height, _reduction;
    private readonly OfficeIccPixelConverter? _colors;
    // Color sums are weighted by alpha; the fourth entry of each group holds the sum of the alpha itself.
    private readonly long[] _sums;

    internal OfficeReducedImageRows(int width, int height, int reduction, OfficeIccPixelConverter? colors) {
        (_width, _height, _reduction, _colors) = (width, height, reduction, colors);
        Image = new OfficeRasterImage((int)OfficeRasterReducedDecoder.ReducedLength(width, reduction),
            (int)OfficeRasterReducedDecoder.ReducedLength(height, reduction));
        _sums = new long[checked(Image.Width * 4)];
    }

    internal OfficeRasterImage Image { get; }

    /// <summary>What the averaging keeps beside the picture.</summary>
    internal static long GetWorkingBytes(int width, int reduction) => OfficeRasterReducedDecoder.ReducedLength(width, reduction) * 32L;

    /// <summary>Adds row <paramref name="y"/>. The rows come in order, and their pixels are converted in place.</summary>
    internal void Add(byte[] pixels, int y, CancellationToken cancellationToken) {
        _colors?.ConvertRow(pixels, _width * 4, cancellationToken);
        for (int x = 0, target = 0, source = 0; x < _width; target += 4) {
            int end = (int)Math.Min(_width, (long)x + _reduction);
            long red = 0L, green = 0L, blue = 0L, opacity = 0L;
            for (; x < end; x++, source += 4) {
                int alpha = pixels[source + 3];
                if (alpha == 0) continue;
                red += pixels[source] * alpha;
                green += pixels[source + 1] * alpha;
                blue += pixels[source + 2] * alpha;
                opacity += alpha;
            }
            _sums[target] += red;
            _sums[target + 1] += green;
            _sums[target + 2] += blue;
            _sums[target + 3] += opacity;
        }
        int rows = y % _reduction + 1;
        if (rows < _reduction && y < _height - 1) return;
        Write(rows, y / _reduction * Image.Width * 4);
        Array.Clear(_sums, 0, _sums.Length);
    }

    private void Write(int rows, int target) {
        byte[] output = Image.PixelBuffer;
        long left = _width;
        for (int index = 0; index < _sums.Length; index += 4, left -= _reduction, target += 4) {
            long opacity = _sums[index + 3];
            if (opacity == 0L) continue;
            long pixels = Math.Min(_reduction, left) * rows;
            output[target] = (byte)((_sums[index] + opacity / 2L) / opacity);
            output[target + 1] = (byte)((_sums[index + 1] + opacity / 2L) / opacity);
            output[target + 2] = (byte)((_sums[index + 2] + opacity / 2L) / opacity);
            output[target + 3] = (byte)((opacity + pixels / 2L) / pixels);
        }
    }
}
