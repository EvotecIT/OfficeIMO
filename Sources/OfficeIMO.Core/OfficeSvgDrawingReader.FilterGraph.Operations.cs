namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    // From this deviation on, three running averages stand in for the bell curve; their cost does not grow with it.
    private const double RunningAverageDeviation = 3D;

    private static double FilterBlurWork(double sigma) => sigma <= 0D ? 1D : sigma < RunningAverageDeviation ? FilterKernelLength(sigma) : 12D;

    private static int FilterKernelLength(double sigma) => sigma <= 0D ? 1 : 2 * (int)Math.Ceiling(3D * sigma) + 1;

    private static float[] BlurFilterPixels(float[] input, int width, int height, double sx, double sy, CancellationToken token) {
        float[] horizontal = BlurFilterAxis(input, width, height, sx, true, token);
        return BlurFilterAxis(horizontal, width, height, sy, false, token);
    }

    private static float[] BlurFilterAxis(float[] input, int width, int height, double sigma, bool horizontal, CancellationToken token) {
        if (sigma < RunningAverageDeviation) return ConvolveFilterPixels(input, width, height, sigma, horizontal, token);
        // Three averages over this length have the variance of the bell curve: 3 * (length * length - 1) / 12 = sigma * sigma.
        double length = Math.Sqrt(4D * sigma * sigma + 1D);
        double radius = (length - 1D) / 2D;
        float[] first = AverageFilterPixels(input, width, height, radius, horizontal, token);
        float[] second = AverageFilterPixels(first, width, height, radius, horizontal, token);
        return AverageFilterPixels(second, width, height, radius, horizontal, token);
    }

    /// <summary>A running average that counts the fraction of a radius through the two pixels at its ends.</summary>
    private static float[] AverageFilterPixels(float[] input, int width, int height, double radius, bool horizontal, CancellationToken token) {
        var output = new float[input.Length];
        int whole = (int)Math.Min(int.MaxValue / 8, Math.Floor(radius));
        double part = radius - Math.Floor(radius), weight = 1D / (2D * radius + 1D);
        int lines = horizontal ? height : width, count = horizontal ? width : height;
        int step = horizontal ? 4 : width * 4, line = horizontal ? width * 4 : 4;
        for (int index = 0; index < lines; index++) {
            if ((index & 15) == 0) token.ThrowIfCancellationRequested();
            for (int c = 0; c < 4; c++) {
                int start = index * line + c;
                double sum = 0D;
                for (int k = 0; k <= whole && k < count; k++) sum += input[start + k * step];
                for (int position = 0; position < count; position++) {
                    double edges = 0D;
                    int before = position - whole - 1, after = position + whole + 1;
                    if (before >= 0) edges += input[start + before * step];
                    if (after < count) edges += input[start + after * step];
                    output[start + position * step] = (float)Math.Max(0D, (sum + part * edges) * weight);
                    if (after < count) sum += input[start + after * step];
                    if (position - whole >= 0) sum -= input[start + (position - whole) * step];
                }
            }
        }
        return output;
    }

    private static float[] ConvolveFilterPixels(float[] input, int width, int height, double sigma, bool horizontal, CancellationToken token) {
        var output = new float[input.Length];
        if (sigma <= 0D) { Array.Copy(input, output, input.Length); return output; }
        int radius = (FilterKernelLength(sigma) - 1) / 2;
        var weights = new double[2 * radius + 1];
        double sum = 0D;
        for (int k = -radius; k <= radius; k++) {
            double distance = k / sigma;
            double weight = Math.Exp(-0.5D * distance * distance);
            weights[k + radius] = weight;
            sum += weight;
        }
        for (int k = 0; k < weights.Length; k++) weights[k] /= sum;
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++) {
                int dest = (y * width + x) * 4;
                for (int k = -radius; k <= radius; k++) {
                    int xx = horizontal ? x + k : x, yy = horizontal ? y : y + k;
                    if (xx < 0 || xx >= width || yy < 0 || yy >= height) continue;
                    int src = (yy * width + xx) * 4;
                    double weight = weights[k + radius];
                    for (int c = 0; c < 4; c++) output[dest + c] += (float)(input[src + c] * weight);
                }
            }
        }
        return output;
    }

    private static float[] OffsetFilterPixels(float[] input, int width, int height, double dx, double dy, CancellationToken token) {
        var output = new float[input.Length];
        // A shift that is whole up to rounding must not blend neighbors.
        if (Math.Abs(dx - Math.Round(dx)) < 1E-6D) dx = Math.Round(dx);
        if (Math.Abs(dy - Math.Round(dy)) < 1E-6D) dy = Math.Round(dy);
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++) SampleFilterPixel(input, width, height, x - dx, y - dy, output, (y * width + x) * 4);
        }
        return output;
    }

    /// <summary>Reads between pixels. Positions outside the image are transparent.</summary>
    private static void SampleFilterPixel(float[] input, int width, int height, double px, double py, float[] output, int dest) {
        if (!(px > -1D) || px >= width || !(py > -1D) || py >= height) return;
        int xx = (int)Math.Floor(px), yy = (int)Math.Floor(py);
        double fx = px - xx, fy = py - yy;
        for (int iy = 0; iy <= 1; iy++) {
            for (int ix = 0; ix <= 1; ix++) {
                int sx = xx + ix, sy = yy + iy;
                if (sx < 0 || sx >= width || sy < 0 || sy >= height) continue;
                double weight = (ix == 0 ? 1D - fx : fx) * (iy == 0 ? 1D - fy : fy);
                if (weight <= 0D) continue;
                int src = (sy * width + sx) * 4;
                for (int c = 0; c < 4; c++) output[dest + c] += (float)(input[src + c] * weight);
            }
        }
    }

    private static float[] MatrixFilterPixels(float[] input, int width, int height, double[] matrix, CancellationToken token) {
        var output = new float[input.Length];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int i = y * width * 4; i < (y + 1) * width * 4; i += 4) {
                double a = input[i + 3];
                double r = a > 0D ? input[i] / a : 0D, g = a > 0D ? input[i + 1] / a : 0D, b = a > 0D ? input[i + 2] / a : 0D;
                double alpha = FilterClamp(matrix[15] * r + matrix[16] * g + matrix[17] * b + matrix[18] * a + matrix[19]);
                for (int c = 0; c < 3; c++) {
                    int row = c * 5;
                    output[i + c] = (float)(FilterClamp(matrix[row] * r + matrix[row + 1] * g + matrix[row + 2] * b + matrix[row + 3] * a + matrix[row + 4]) * alpha);
                }
                output[i + 3] = (float)alpha;
            }
        }
        return output;
    }

    private static float[] TransferFilterPixels(float[] input, int width, int height, Func<double, double>?[] curves, CancellationToken token) {
        const int Steps = 4096;
        var tables = new float[4][];
        for (int channel = 0; channel < 4; channel++) {
            tables[channel] = new float[Steps + 1];
            for (int step = 0; step <= Steps; step++) {
                double value = step / (double)Steps;
                double mapped = curves[channel]?.Invoke(value) ?? value;
                tables[channel][step] = FiniteFilterNumber(mapped) ? (float)FilterClamp(mapped) : value > 0D ? 1F : 0F;
            }
        }
        var output = new float[input.Length];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int i = y * width * 4; i < (y + 1) * width * 4; i += 4) {
                double a = input[i + 3];
                float alpha = tables[3][(int)Math.Round(FilterClamp(a) * Steps)];
                for (int c = 0; c < 3; c++) output[i + c] = tables[c][(int)Math.Round(FilterClamp(a > 0D ? input[i + c] / a : 0D) * Steps)] * alpha;
                output[i + 3] = alpha;
            }
        }
        return output;
    }

    private static float[] FloodFilterPixels(int width, int height, OfficeColor color, bool linear, CancellationToken token) {
        var output = new float[checked(width * height * 4)];
        float alpha = color.A / 255F;
        float r = Level(color.R), g = Level(color.G), b = Level(color.B);
        for (int i = 0; i < output.Length; i += 4) {
            if (i % (width * 4) == 0) token.ThrowIfCancellationRequested();
            output[i] = r;
            output[i + 1] = g;
            output[i + 2] = b;
            output[i + 3] = alpha;
        }
        return output;

        float Level(byte value) => (float)(linear ? FilterSrgbToLinear(value / 255D) : value / 255D) * alpha;
    }

    private static void PaintFilterPixels(float[] source, float[] target, int width, int height, CancellationToken token) {
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int i = y * width * 4; i < (y + 1) * width * 4; i += 4) {
                float rest = 1F - source[i + 3];
                for (int c = 0; c < 4; c++) target[i + c] = source[i + c] + target[i + c] * rest;
            }
        }
    }

    private static float[] CompositeFilterPixels(float[] source, float[] backdrop, int width, int height, string mode, double[] factors, CancellationToken token) {
        var output = new float[source.Length];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int i = y * width * 4; i < (y + 1) * width * 4; i += 4) {
                double sa = source[i + 3], ba = backdrop[i + 3];
                if (mode is "arithmetic") {
                    double alpha = Arithmetic(sa, ba);
                    for (int c = 0; c < 3; c++) output[i + c] = (float)Math.Min(alpha, Arithmetic(source[i + c], backdrop[i + c]));
                    output[i + 3] = (float)alpha;
                    continue;
                }
                (double fs, double fb) = mode switch {
                    "in" => (ba, 0D),
                    "out" => (1D - ba, 0D),
                    "atop" => (ba, 1D - sa),
                    "xor" => (1D - ba, 1D - sa),
                    "lighter" => (1D, 1D),
                    _ => (1D, 1D - sa)
                };
                for (int c = 0; c < 4; c++) output[i + c] = (float)Math.Min(1D, source[i + c] * fs + backdrop[i + c] * fb);
            }
        }
        return output;

        double Arithmetic(double s, double b) => FilterClamp(factors[0] * s * b + factors[1] * s + factors[2] * b + factors[3]);
    }

    private static float[] BlendFilterPixels(float[] source, float[] backdrop, int width, int height, OfficeBlendMode mode, CancellationToken token) {
        var output = new float[source.Length];
        bool whole = mode is OfficeBlendMode.Hue or OfficeBlendMode.Saturation or OfficeBlendMode.Color or OfficeBlendMode.Luminosity;
        var sourceColor = new double[3];
        var backdropColor = new double[3];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int i = y * width * 4; i < (y + 1) * width * 4; i += 4) {
                double sa = source[i + 3], ba = backdrop[i + 3];
                for (int c = 0; c < 3; c++) {
                    sourceColor[c] = sa > 0D ? source[i + c] / sa : 0D;
                    backdropColor[c] = ba > 0D ? backdrop[i + c] / ba : 0D;
                }
                double[]? mixed = whole && sa > 0D && ba > 0D ? OfficeRasterCanvas.BlendHueSaturationLuminosity(backdropColor, sourceColor, mode) : null;
                for (int c = 0; c < 3; c++) {
                    double blend = mixed != null ? mixed[c] : whole ? 0D : OfficeRasterCanvas.BlendComponent(backdropColor[c], sourceColor[c], mode);
                    output[i + c] = (float)((1D - ba) * source[i + c] + (1D - sa) * backdrop[i + c] + sa * ba * blend);
                }
                output[i + 3] = (float)(sa + ba * (1D - sa));
            }
        }
        return output;
    }

    /// <summary>Takes the darkest or lightest value within a rectangle around each pixel, one axis after the other.</summary>
    private static float[] MorphologyFilterPixels(float[] input, int width, int height, double radiusX, double radiusY, bool dilate, CancellationToken token) {
        int rx = (int)Math.Min(width, Math.Round(Math.Abs(radiusX))), ry = (int)Math.Min(height, Math.Round(Math.Abs(radiusY)));
        // Without any extent the step does nothing; an extent of zero in one direction leaves only the other one.
        if (rx == 0 && ry == 0) return (float[])input.Clone();
        return Extreme(Extreme(input, rx, true), ry, false);

        float[] Extreme(float[] source, int radius, bool horizontal) {
            if (radius == 0) return source;
            var output = new float[source.Length];
            for (int y = 0; y < height; y++) {
                token.ThrowIfCancellationRequested();
                for (int x = 0; x < width; x++) {
                    int dest = (y * width + x) * 4, position = horizontal ? x : y, count = horizontal ? width : height;
                    int step = horizontal ? 4 : width * 4;
                    bool outside = position < radius || position + radius >= count;
                    for (int c = 0; c < 4; c++) {
                        float value = dilate || outside ? 0F : 1F;
                        if (dilate || !outside) {
                            int from = Math.Max(-radius, -position), to = Math.Min(radius, count - 1 - position);
                            for (int k = from; k <= to; k++) {
                                float candidate = source[dest + c + k * step];
                                if (dilate ? candidate > value : candidate < value) value = candidate;
                            }
                        }
                        output[dest + c] = value;
                    }
                }
            }
            return output;
        }
    }

    private static float[] ConvolveKernelPixels(float[] input, int width, int height, SvgFilterNode node, CancellationToken token) {
        int columns = (int)node.Values[0], rows = (int)node.Values[1], targetX = (int)node.Values[2], targetY = (int)node.Values[3];
        double divisor = node.Values[4], bias = node.Values[5];
        bool preserveAlpha = node.X > 0D;
        var output = new float[input.Length];
        var sums = new double[4];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++) {
                Array.Clear(sums, 0, 4);
                for (int row = 0; row < rows; row++) {
                    for (int column = 0; column < columns; column++) {
                        // The kernel lies turned by half a circle over the pixels.
                        double weight = node.Values[6 + (rows - 1 - row) * columns + columns - 1 - column];
                        int sx = Edge(x - targetX + column, width), sy = Edge(y - targetY + row, height);
                        if (weight == 0D || sx < 0 || sy < 0) continue;
                        int src = (sy * width + sx) * 4;
                        double alpha = input[src + 3];
                        for (int c = 0; c < 3; c++) sums[c] += weight * (preserveAlpha ? alpha > 0D ? input[src + c] / alpha : 0D : input[src + c]);
                        sums[3] += weight * alpha;
                    }
                }
                int dest = (y * width + x) * 4;
                double own = input[dest + 3];
                double result = preserveAlpha ? own : FilterClamp(sums[3] / divisor + bias);
                for (int c = 0; c < 3; c++) {
                    output[dest + c] = (float)(preserveAlpha
                        ? FilterClamp(sums[c] / divisor + bias) * result
                        : Math.Min(result, FilterClamp(sums[c] / divisor + bias)));
                }
                output[dest + 3] = (float)result;
            }
        }
        return output;

        int Edge(int position, int count) {
            if (position >= 0 && position < count) return position;
            return node.Mode switch {
                "none" => -1,
                "wrap" => ((position % count) + count) % count,
                _ => position < 0 ? 0 : count - 1
            };
        }
    }

    private static float[] DisplaceFilterPixels(float[] input, float[] map, int width, int height, double scaleX, double scaleY,
        int channelX, int channelY, CancellationToken token) {
        var output = new float[input.Length];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int x = 0; x < width; x++) {
                int dest = (y * width + x) * 4;
                SampleFilterPixel(input, width, height, x + scaleX * (Read(channelX) - 0.5D), y + scaleY * (Read(channelY) - 0.5D), output, dest);

                double Read(int channel) => channel == 3 ? map[dest + 3] : map[dest + 3] > 0F ? map[dest + channel] / map[dest + 3] : 0D;
            }
        }
        return output;
    }

    private static float[] TileFilterPixels(float[] input, int width, int height, SvgInteractiveBounds tile, CancellationToken token) {
        var output = new float[input.Length];
        int left = (int)Math.Round(tile.Left), top = (int)Math.Round(tile.Top);
        int tileWidth = (int)Math.Round(tile.Right) - left, tileHeight = (int)Math.Round(tile.Bottom) - top;
        if (tileWidth <= 0 || tileHeight <= 0) return output;
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            int sy = top + ((y - top) % tileHeight + tileHeight) % tileHeight;
            if (sy < 0 || sy >= height) continue;
            for (int x = 0; x < width; x++) {
                int sx = left + ((x - left) % tileWidth + tileWidth) % tileWidth;
                if (sx >= 0 && sx < width) Array.Copy(input, (sy * width + sx) * 4, output, (y * width + x) * 4, 4);
            }
        }
        return output;
    }
}
