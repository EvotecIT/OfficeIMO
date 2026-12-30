namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    private static void FillVp8lSourcePixels(byte[] rgba, int source, uint[] pixels, int destination, int count,
        CancellationToken cancellationToken, Action<OfficeRasterEncodingCheckpoint>? checkpointObserver = null) {
        for (int index = 0; index < count; index++) {
            if ((index & 4095) == 0) {
                checkpointObserver?.Invoke(OfficeRasterEncodingCheckpoint.WebpCompressionBlock);
                cancellationToken.ThrowIfCancellationRequested();
            }
            pixels[destination + index] = PackRgba(rgba, (source + index) * 4);
        }
    }

    // The decoder's neighbourhood: the first row predicts from the left, the first column from above,
    // and the last column's top-right neighbour is the first pixel of the current row.
    private static uint PredictVp8lPixel(uint[] pixels, int width, int x, int y, int mode) {
        int position = y * width + x;
        if (y == 0) return x == 0 ? 0xFF000000U : pixels[position - 1];
        if (x == 0) return pixels[position - width];
        uint topRight = x + 1 < width ? pixels[position - width + 1] : pixels[y * width];
        return PredictVp8l(mode, pixels[position - 1], pixels[position - width], pixels[position - width - 1], topRight);
    }

    /// <summary>Writes the residuals of part of one row under one mode.</summary>
    internal static void WriteVp8lResiduals(uint[] pixels, int width, int y, int startX, int endX, int mode,
        bool subtractGreen, uint[] residuals, int destination) {
        int x = startX;
        int offset = destination - startX;
        int row = y * width;
        while (x < endX) {
#if NET8_0_OR_GREATER
            if (y > 0 && x > 0) {
                x += SubtractVp8lPredictionVector(pixels, row + x, width, endX - x, mode, subtractGreen, residuals, offset + x);
                if (x == endX) return;
            }
#endif
            uint residual = SubtractArgb(pixels[row + x], PredictVp8lPixel(pixels, width, x, y, mode));
            residuals[offset + x] = subtractGreen ? SubtractGreenFromResidual(residual) : residual;
            x++;
        }
    }

    private static uint SubtractGreenFromResidual(uint value) {
        uint green = (value >> 8) & 255U;
        return (value & 0xFF00FF00U) | (((value & 0x00FF00FFU) + 0x01000100U - green * 0x00010001U) & 0x00FF00FFU);
    }

    /// <summary>
    /// Decides subtract-green from gradient residuals of a row sample: it pays when red and blue
    /// follow green, which holds for most photographs and many rendered images.
    /// </summary>
    private static bool ShouldSubtractVp8lGreen(uint[] pixels, int width, int height, CancellationToken cancellationToken) {
        var counts = new int[4 * 256];
        var residuals = new uint[width];
        int step = Math.Max(1, height / 64), samples = 0;
        for (int y = 1; y < height; y += step) {
            cancellationToken.ThrowIfCancellationRequested();
            WriteVp8lResiduals(pixels, width, y, 1, width, 11, false, residuals, 1);
            for (int x = 1; x < width; x++) {
                uint residual = residuals[x];
                int red = (int)(residual >> 16) & 255, green = (int)(residual >> 8) & 255, blue = (int)residual & 255;
                counts[red]++;
                counts[256 + blue]++;
                counts[512 + ((red - green) & 255)]++;
                counts[768 + ((blue - green) & 255)]++;
                samples++;
            }
        }
        if (samples == 0) return false;
        return Vp8lShannonBits(counts, 512, 256) + Vp8lShannonBits(counts, 768, 256) + 16 <
            Vp8lShannonBits(counts, 0, 256) + Vp8lShannonBits(counts, 256, 256);
    }

    /// <summary>
    /// Chooses a predictor per tile by the bits its residuals would take under a code fitted to the
    /// residuals chosen so far, then writes the residuals (green already subtracted when requested).
    /// </summary>
    /// <remarks>The first <paramref name="context"/> rows of the pixels come before the image and are only predicted from.</remarks>
    private static uint[] SelectVp8lPredictors(uint[] pixels, uint[] residuals, int width, int height, int bits,
        int[] modes, bool subtractGreen, CancellationToken cancellationToken, int context = 0) {
        int size = 1 << bits;
        int columns = DivideRoundUp(width, size), rows = DivideRoundUp(height, size);
        var map = new uint[columns * rows];
        var accumulated = new int[4 * 256];
        var costs = new float[4 * 256];
        int accumulatedCount = 0;
        UpdateVp8lResidualCosts(accumulated, accumulatedCount, costs);
        var tileResiduals = new uint[size];
        // No residuals of this many pixels can score less: float sums never shrink when a term grows.
        var floors = new float[size * size + 1];
        for (int tileY = 0; tileY < rows; tileY++) {
            cancellationToken.ThrowIfCancellationRequested();
            int startY = context + tileY * size, endY = Math.Min(startY + size, context + height);
            FillVp8lScoreFloors(costs, floors);
            for (int tileX = 0; tileX < columns; tileX++) {
                int startX = tileX * size, endX = Math.Min(startX + size, width);
                float floor = floors[Math.Max(0, endX - Math.Max(1, startX)) * Math.Max(0, endY - Math.Max(1, startY))] * 0.99f;
                // Keeping the neighbours' mode makes the predictor map cheaper; it wins small ties.
                int leftOrder = tileX > 0 ? Array.IndexOf(modes, (int)(map[tileY * columns + tileX - 1] >> 8) & 255) : -1;
                int topOrder = tileY > 0 ? Array.IndexOf(modes, (int)(map[(tileY - 1) * columns + tileX] >> 8) & 255) : -1;
                float bestScore = float.MaxValue;
                int bestOrder = modes.Length;
                // A neighbour's mode usually wins, and with a low score known first the others give up after a row
                // or two. The order changes nothing else: among equal scores the mode listed first is kept.
                for (int turn = -2; turn < modes.Length; turn++) {
                    int order = turn == -2 ? leftOrder : turn == -1 ? topOrder : turn;
                    if (order < 0 || turn == -1 && order == leftOrder || turn >= 0 && (order == leftOrder || order == topOrder)) continue;
                    int mode = modes[order];
                    float weight = order == leftOrder || order == topOrder ? 0.99f : 1f;
                    float score = ScoreVp8lPredictor(pixels, width, startX, endX, startY, endY, mode, subtractGreen, costs,
                        tileResiduals, weight, bestScore);
                    if (score < bestScore || score == bestScore && order < bestOrder) {
                        bestScore = score;
                        bestOrder = order;
                        // Only a mode listed earlier could still tie with the lowest score there is.
                        if (bestScore <= floor && order == 0) break;
                    }
                }
                int best = modes[bestOrder];
                map[tileY * columns + tileX] = 0xFF000000U | (uint)best << 8;
                for (int y = startY; y < endY; y++) {
                    int row = (y - context) * width;
                    WriteVp8lResiduals(pixels, width, y, startX, endX, best, subtractGreen, residuals, row + startX);
                    for (int position = row + startX; position < row + endX; position++) {
                        uint residual = residuals[position];
                        accumulated[residual & 255]++;
                        accumulated[256 + ((residual >> 8) & 255)]++;
                        accumulated[512 + ((residual >> 16) & 255)]++;
                        accumulated[768 + (residual >> 24)]++;
                        accumulatedCount++;
                    }
                }
            }
            UpdateVp8lResidualCosts(accumulated, accumulatedCount, costs);
        }
        return map;
    }

    // The least each pixel count can score, summed exactly as ScoreVp8lPredictor sums residuals.
    private static void FillVp8lScoreFloors(float[] costs, float[] floors) {
        var lowest = new float[4];
        for (int channel = 0; channel < 4; channel++) {
            lowest[channel] = float.MaxValue;
            for (int value = 0; value < 256; value++) lowest[channel] = Math.Min(lowest[channel], costs[channel * 256 + value]);
        }
        float pixel = lowest[0] + lowest[1] + lowest[2] + lowest[3];
        for (int count = 1; count < floors.Length; count++) floors[count] = floors[count - 1] + pixel;
    }

    // Bits of one tile's residuals under one mode. Rows and columns zero are predicted the same way by
    // every mode, so they are left out. Costs are never negative, so a mode is dropped after the row that
    // takes its weighted score past the limit.
    private static float ScoreVp8lPredictor(uint[] pixels, int width, int startX, int endX, int startY, int endY, int mode,
        bool subtractGreen, float[] costs, uint[] residuals, float weight, float limit) {
        float score = 0;
        int firstX = Math.Max(1, startX), count = endX - firstX;
        for (int y = Math.Max(1, startY); y < endY; y++) {
            WriteVp8lResiduals(pixels, width, y, firstX, endX, mode, subtractGreen, residuals, 0);
            for (int index = 0; index < count; index++) {
                uint residual = residuals[index];
                score += costs[residual & 255] + costs[256 + ((residual >> 8) & 255)] +
                    costs[512 + ((residual >> 16) & 255)] + costs[768 + (residual >> 24)];
            }
            if (score * weight > limit) break;
        }
        return score * weight;
    }

    /// <summary>Predicts every pixel with one mode and returns the matching (uniform) predictor map.</summary>
    private static uint[] ApplyVp8lUniformPredictor(uint[] pixels, uint[] residuals, int width, int height, int bits,
        int mode, bool subtractGreen, CancellationToken cancellationToken) {
        PredictVp8lRows(pixels, residuals, width, height, mode, subtractGreen, cancellationToken);
        var map = new uint[DivideRoundUp(width, 1 << bits) * DivideRoundUp(height, 1 << bits)];
        for (int index = 0; index < map.Length; index++) map[index] = 0xFF000000U | (uint)mode << 8;
        return map;
    }

    private static void PredictVp8lRows(uint[] pixels, uint[] residuals, int width, int height, int mode, bool subtractGreen,
        CancellationToken cancellationToken, int context = 0) {
        for (int y = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            WriteVp8lResiduals(pixels, width, y + context, 0, width, mode, subtractGreen, residuals, y * width);
        }
    }

    // Bits per residual value under the residuals so far; the prior keeps unseen values plausible
    // and favours small magnitudes before anything has been seen.
    private static void UpdateVp8lResidualCosts(int[] accumulated, int count, float[] costs) {
        for (int channel = 0; channel < 4; channel++) {
            double total = count + 256.0 * 0.5;
            for (int value = 0; value < 256; value++) {
                int magnitude = Math.Min(value, 256 - value);
                double prior = 0.5 * 4.0 / (4.0 + magnitude);
                costs[channel * 256 + value] = (float)Log2((total + 256) / (accumulated[channel * 256 + value] + prior + 0.05));
            }
        }
    }

    /// <summary>
    /// Fits the three cross-colour multipliers per tile, searching coarse to fine, and applies them.
    /// Returns an empty map when the saving would not pay for the map.
    /// </summary>
    private static uint[] SelectVp8lColorTransform(uint[] residuals, int width, int height, int bits, int sampleStep,
        CancellationToken cancellationToken) {
        int size = 1 << bits;
        int columns = DivideRoundUp(width, size), rows = DivideRoundUp(height, size);
        var map = new uint[columns * rows];
        var counts = new int[256];
        var samples = new Vp8lColorSamples(Math.Min(size, width) * Math.Min(size, height), sampleStep);
        double savings = 0;
        for (int tileY = 0; tileY < rows; tileY++) {
            cancellationToken.ThrowIfCancellationRequested();
            int startY = tileY * size, endY = Math.Min(startY + size, height);
            for (int tileX = 0; tileX < columns; tileX++) {
                int startX = tileX * size, endX = Math.Min(startX + size, width);
                samples.Clear();
                for (int y = startY; y < endY; y += sampleStep) {
                    for (int x = startX; x < endX; x += sampleStep) samples.Add(residuals[y * width + x]);
                }
                uint left = tileX > 0 ? map[tileY * columns + tileX - 1] : 0U;
                uint top = tileY > 0 ? map[(tileY - 1) * columns + tileX] : 0U;
                int greenToRed = SearchVp8lMultiplier(samples, counts, Vp8lColorTarget.Red, 0,
                    (sbyte)left, (sbyte)top);
                int greenToBlue = SearchVp8lMultiplier(samples, counts, Vp8lColorTarget.BlueFromGreen, 0,
                    (sbyte)(left >> 8), (sbyte)(top >> 8));
                int redToBlue = SearchVp8lMultiplier(samples, counts, Vp8lColorTarget.BlueFromRed, greenToBlue,
                    (sbyte)(left >> 16), (sbyte)(top >> 16));
                greenToBlue = SearchVp8lMultiplier(samples, counts, Vp8lColorTarget.BlueFromGreen, redToBlue,
                    greenToBlue, greenToBlue);
                double original = Vp8lColorCost(samples, counts, Vp8lColorTarget.Red, 0, 0) +
                    Vp8lColorCost(samples, counts, Vp8lColorTarget.BlueFromGreen, 0, 0);
                double transformed = Vp8lColorCost(samples, counts, Vp8lColorTarget.Red, greenToRed, 0) +
                    Vp8lColorCost(samples, counts, Vp8lColorTarget.BlueFromGreen, greenToBlue, redToBlue);
                savings += (original - transformed) * sampleStep * sampleStep;
                map[tileY * columns + tileX] = 0xFF000000U | (uint)(redToBlue & 255) << 16 |
                    (uint)(greenToBlue & 255) << 8 | (uint)(greenToRed & 255);
            }
        }
        if (savings <= map.Length * 12L + 256L) return Array.Empty<uint>();
        ApplyVp8lColorTransform(residuals, width, height, bits, map, cancellationToken);
        return map;
    }

    private static void ApplyVp8lColorTransform(uint[] residuals, int width, int height, int bits, uint[] map, CancellationToken cancellationToken) {
        int columns = DivideRoundUp(width, 1 << bits);
        for (int y = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            int rowStart = y * width;
            for (int x = 0; x < width; x++) {
                uint data = map[(y >> bits) * columns + (x >> bits)];
                residuals[rowStart + x] = ApplyVp8lColorTransform(residuals[rowStart + x], data);
            }
        }
    }

    private static uint ApplyVp8lColorTransform(uint color, uint data) {
        int green = (int)(color >> 8) & 255, red = (int)(color >> 16) & 255, blue = (int)color & 255;
        int newRed = (red - ColorTransformDelta(unchecked((sbyte)data), green)) & 255;
        int newBlue = (blue - ColorTransformDelta(unchecked((sbyte)(data >> 8)), green) -
            ColorTransformDelta(unchecked((sbyte)(data >> 16)), red)) & 255;
        return (color & 0xFF00FF00U) | (uint)(newRed << 16 | newBlue);
    }

    /// <summary>
    /// The sampled residuals of one tile with how often each occurs. A search weighs dozens of multipliers against
    /// the same samples, and drawings repeat a few residuals many times. A color may be listed more than once.
    /// </summary>
    private sealed class Vp8lColorSamples {
        private const int SlotBits = 10;
        private readonly int[] _slots = new int[1 << SlotBits];

        internal Vp8lColorSamples(int pixels, int step) {
            int capacity = step == 1 ? pixels : pixels / 2 + 1;
            Colors = new uint[capacity];
            Weights = new int[capacity];
        }

        internal uint[] Colors { get; }
        internal int[] Weights { get; }
        internal int Count { get; private set; }

        internal void Clear() => Count = 0;

        internal void Add(uint residual) {
            uint color = residual & 0xFFFFFFU;
            // A slot may be left from an earlier tile, so it counts only when it names a listed color.
            ref int slot = ref _slots[(int)((0x1E35A7BDU * color) >> (32 - SlotBits))];
            if (slot < Count && Colors[slot] == color) {
                Weights[slot]++;
                return;
            }
            slot = Count;
            Colors[Count] = color;
            Weights[Count++] = 1;
        }
    }

    private enum Vp8lColorTarget {
        Red,
        BlueFromGreen,
        BlueFromRed
    }

    private static int SearchVp8lMultiplier(Vp8lColorSamples samples, int[] counts, Vp8lColorTarget target,
        int other, int left, int top) {
        int best = 0;
        double bestCost = Cost(0);
        // Keeping a neighbour's value keeps the map cheap; a new value must clearly win.
        Consider(left, 0.5);
        Consider(top, 0.5);
        for (int value = -128; value < 128; value += 32) Consider(value, 2);
        for (int step = 16; step >= 1; step >>= 1) {
            int center = best;
            Consider(center - step, 2);
            Consider(center + step, 2);
        }
        return best;

        void Consider(int value, double penalty) {
            if (value < -128 || value > 127 || value == best) return;
            double cost = Cost(value) + (value == left || value == top ? 0 : penalty);
            if (cost < bestCost) {
                bestCost = cost;
                best = value;
            }
        }

        double Cost(int value) => target switch {
            Vp8lColorTarget.Red => Vp8lColorCost(samples, counts, target, value, 0),
            Vp8lColorTarget.BlueFromGreen => Vp8lColorCost(samples, counts, target, value, other),
            _ => Vp8lColorCost(samples, counts, target, other, value)
        };
    }

    // Shannon bits of the transformed red or blue channel over the tile sample.
    private static double Vp8lColorCost(Vp8lColorSamples samples, int[] counts, Vp8lColorTarget target,
        int greenMultiplier, int redMultiplier) {
        Array.Clear(counts, 0, counts.Length);
        uint[] colors = samples.Colors;
        int[] weights = samples.Weights;
        int count = Math.Min(samples.Count, Math.Min(colors.Length, weights.Length));
        if (target == Vp8lColorTarget.Red) {
            for (int index = 0; index < count; index++) {
                uint color = colors[index];
                int red = (int)(color >> 16) & 255, green = (int)(color >> 8) & 255;
                counts[(red - ColorTransformDelta(greenMultiplier, green)) & 255] += weights[index];
            }
        } else {
            for (int index = 0; index < count; index++) {
                uint color = colors[index];
                int red = (int)(color >> 16) & 255, green = (int)(color >> 8) & 255, blue = (int)color & 255;
                counts[(blue - ColorTransformDelta(greenMultiplier, green) - ColorTransformDelta(redMultiplier, red)) & 255] += weights[index];
            }
        }
        return Vp8lShannonBits(counts, 0, 256);
    }

    private static uint PackRgba(byte[] rgba, int offset) =>
        (uint)(rgba[offset + 3] << 24 | rgba[offset] << 16 | rgba[offset + 1] << 8 | rgba[offset + 2]);

    private static uint SubtractArgb(uint value, uint predictor) {
        // Byte-wise subtraction modulo 256: borrow-free on the even and odd lanes separately.
        uint evenLanes = (value & 0x00FF00FFU) + 0x01000100U - (predictor & 0x00FF00FFU);
        uint oddLanes = ((value >> 8) & 0x00FF00FFU) + 0x01000100U - ((predictor >> 8) & 0x00FF00FFU);
        return (evenLanes & 0x00FF00FFU) | (oddLanes & 0x00FF00FFU) << 8;
    }
}
