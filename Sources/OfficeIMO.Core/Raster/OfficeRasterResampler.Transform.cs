namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterResampler {
    /// <summary>Resamples an affine-transformed image into a bounded canvas, filling uncovered pixels with the background.</summary>
    /// <remarks>Coordinates describe pixel edges. Source pixels are never modified. Sampling uses premultiplied alpha.</remarks>
    public static OfficeRasterImage Transform(OfficeRasterImage source, OfficeTransform sourceToDestination,
        int width, int height, OfficeColor? background = null, CancellationToken cancellationToken = default) {
        OfficeTransform inverse = sourceToDestination.Invert();
        return TransformMapped(source, inverse.TransformPoint, width, height, background, cancellationToken);
    }

    internal static OfficeRasterImage TransformMapped(OfficeRasterImage source, Func<OfficePoint, OfficePoint> destinationToSource,
        int width, int height, OfficeColor? background, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        OfficeRasterGuards.EnsureOutputPixels(width, height, "Transformed raster exceeds the managed image limit.");
        EnsureSimpleWorkingSet(source, width, height, retainedManagedBytes: 0L);
        OfficeColor fill = background ?? OfficeColor.White;
        cancellationToken.ThrowIfCancellationRequested();
        var result = new OfficeRasterImage(width, height);
        byte[] pixels = source.PixelBuffer, output = result.PixelBuffer;
        int stride = source.Width * 4;
        for (int y = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++) {
                if ((x & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                OfficePoint point = destinationToSource(new OfficePoint(x + 0.5D, y + 0.5D));
                double sx = point.X - 0.5D, sy = point.Y - 0.5D;
                // Avoid narrowing enormous inverse coordinates before rejecting pixels outside the source.
                if (sx < -1D || sy < -1D || sx > source.Width || sy > source.Height) {
                    result.SetPixel(x, y, fill);
                    continue;
                }
                int left = (int)Math.Floor(sx), top = (int)Math.Floor(sy);
                double fx = sx - left, fy = sy - top;
                if (left >= 0 && top >= 0 && left + 1 < source.Width && top + 1 < source.Height) {
                    int first = top * stride + left * 4, second = first + stride;
                    if ((pixels[first + 3] & pixels[first + 7] & pixels[second + 3] & pixels[second + 7]) == 255) {
                        // Pages are opaque nearly everywhere, and large.
                        double w1 = (1D - fx) * (1D - fy), w2 = fx * (1D - fy), w3 = (1D - fx) * fy, w4 = fx * fy;
                        int target = (y * width + x) * 4;
                        for (int channel = 0; channel < 3; channel++)
                            output[target + channel] = (byte)(pixels[first + channel] * w1 + pixels[first + 4 + channel] * w2 + pixels[second + channel] * w3 + pixels[second + 4 + channel] * w4 + 0.5D);
                        output[target + 3] = 255;
                        continue;
                    }
                }
                double r = 0D, g = 0D, b = 0D, a = 0D;
                Add(left, top, (1D - fx) * (1D - fy));
                Add(left + 1, top, fx * (1D - fy));
                Add(left, top + 1, (1D - fx) * fy);
                Add(left + 1, top + 1, fx * fy);
                result.SetPixel(x, y, a <= 0D ? OfficeColor.FromRgba(0, 0, 0, 0) :
                    OfficeColor.FromRgba(Channel(r / a), Channel(g / a), Channel(b / a), Channel(a * 255D)));

                void Add(int px, int py, double weight) {
                    OfficeColor color = px < 0 || py < 0 || px >= source.Width || py >= source.Height ? fill : source.GetPixel(px, py);
                    double alpha = color.A / 255D * weight;
                    r += color.R * alpha; g += color.G * alpha; b += color.B * alpha; a += alpha;
                }
            }
        }
        return result;
    }

    private static byte Channel(double value) => (byte)Math.Max(0D, Math.Min(255D, Math.Round(value)));
}