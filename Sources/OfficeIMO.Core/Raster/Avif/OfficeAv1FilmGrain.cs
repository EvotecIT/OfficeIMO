namespace OfficeIMO.Drawing;

/// <summary>Film grain of a picture: its parameters (AV1 5.9.30) and how the noise is added to the decoded samples (7.18.3).</summary>
/// <remarks>The encoder removed the grain of the source and describes it instead, so a picture without it looks smoother than intended.</remarks>
internal static partial class OfficeAv1FilmGrain {
    private const int GrainRows = 73, GrainColumns = 82, StripeRows = 34;

    internal sealed class Parameters {
        internal int Seed;
        /// <summary>Points of the piecewise linear scaling per plane, as value and scaling. Chroma shares the luma points when it is scaled from luma.</summary>
        internal readonly byte[][] Points = { Array.Empty<byte>(), Array.Empty<byte>(), Array.Empty<byte>() };
        internal bool ChromaFromLuma;
        internal int ScalingShift, Lag, CoefficientShift, ScaleShift;
        internal readonly int[][] Coefficients = { new int[24], new int[25], new int[25] };
        /// <summary>Weights and offset that turn the luma and chroma sample into the index of the scaling function.</summary>
        internal readonly int[] ChromaWeight = new int[3], LumaWeight = new int[3], Offset = new int[3];
        internal bool Overlap, RestrictedRange;

        internal bool Applies(int plane) => Points[plane].Length > 0;
    }

    /// <summary>Reads the parameters that follow the other fields of a shown key frame; null when the picture has no grain.</summary>
    internal static Parameters? Read(OfficeAv1Bits bits, OfficeAv1StillSequence sequence) {
        if (!sequence.FilmGrain || !bits.Flag()) return null;
        var grain = new Parameters { Seed = bits.Read(16) };
        grain.Points[0] = ReadPoints(bits, 14);
        grain.ChromaFromLuma = !sequence.Monochrome && bits.Flag();
        bool halved = sequence.SubsamplingX == 1 && sequence.SubsamplingY == 1;
        if (grain.ChromaFromLuma) {
            grain.Points[1] = grain.Points[2] = grain.Points[0];
        } else if (!sequence.Monochrome && !(halved && grain.Points[0].Length == 0)) {
            grain.Points[1] = ReadPoints(bits, 10);
            grain.Points[2] = ReadPoints(bits, 10);
            if (halved && grain.Applies(1) != grain.Applies(2)) throw new FormatException("AV1 film grain covers only one 4:2:0 chroma plane.");
        }
        grain.ScalingShift = bits.Read(2) + 8;
        grain.Lag = bits.Read(2);
        int positions = 2 * grain.Lag * (grain.Lag + 1);
        for (int plane = 0; plane < 3; plane++) {
            if (plane == 0 ? !grain.Applies(0) : !grain.ChromaFromLuma && !grain.Applies(plane)) continue;
            int count = positions + (plane > 0 && grain.Applies(0) ? 1 : 0);
            for (int i = 0; i < count; i++) grain.Coefficients[plane][i] = bits.Read(8) - 128;
        }
        grain.CoefficientShift = bits.Read(2) + 6;
        grain.ScaleShift = bits.Read(2);
        for (int plane = 1; plane < 3; plane++) {
            if (grain.ChromaFromLuma || !grain.Applies(plane)) continue;
            grain.ChromaWeight[plane] = bits.Read(8) - 128;
            grain.LumaWeight[plane] = bits.Read(8) - 128;
            grain.Offset[plane] = bits.Read(9) - 256;
        }
        grain.Overlap = bits.Flag();
        grain.RestrictedRange = bits.Flag();
        return grain;
    }

    private static byte[] ReadPoints(OfficeAv1Bits bits, int maximum) {
        int count = bits.Read(4);
        if (count > maximum) throw new FormatException("AV1 film grain has too many scaling points.");
        var points = new byte[count * 2];
        for (int i = 0; i < points.Length; i += 2) {
            points[i] = (byte)bits.Read(8);
            points[i + 1] = (byte)bits.Read(8);
            if (i > 0 && points[i] <= points[i - 2]) throw new FormatException("AV1 film grain scaling points are out of order.");
        }
        return points;
    }

    /// <summary>Adds the noise to the samples in place, one stripe of 32 luma rows after another.</summary>
    internal static void Apply(OfficeAv1ReconstructedFrame frame, Parameters grain, bool identityMatrix, OfficeRasterDecodeOptions options) {
        int planes = frame.PlaneCount;
        if (grain.ChromaFromLuma && grain.RestrictedRange && !grain.Applies(0)) {
            // Chroma scaled from luma without any luma points gets no noise, but it is still limited to the restricted range.
            for (int plane = 1; plane < planes; plane++) RestrictRange(frame, plane, identityMatrix);
        }
        long working = 0;
        for (int plane = 0; plane < planes; plane++) working += 2L * sizeof(short) * StripeRows * frame.Width;
        if (options.RetainedManagedBytes > OfficeRasterGuards.MaxDecodedBytes - frame.StorageBytes - working)
            throw new FormatException("AV1 film grain exceeds retained memory.");
        int depthShift = frame.BitDepth - 8;
        int minimum = -(128 << depthShift), maximum = (128 << depthShift) - 1;
        var templates = new short[planes][];
        var scaling = new int[planes][];
        for (int plane = 0; plane < planes; plane++) {
            if (plane == 0 || grain.Applies(plane)) templates[plane] = CreateTemplate(grain, plane, frame, plane == 0 ? null : templates[0], minimum, maximum);
            if (grain.Applies(plane)) scaling[plane] = CreateScaling(grain.Points[plane], frame.BitDepth);
        }
        // The rows after the 32nd of a stripe blend into the next one, so the stripe before stays around.
        var current = new short[planes][];
        var previous = new short[planes][];
        for (int plane = 0; plane < planes; plane++) {
            if (!grain.Applies(plane)) continue;
            int subX = plane == 0 ? 0 : frame.SubsamplingX, subY = plane == 0 ? 0 : frame.SubsamplingY;
            int size = (StripeRows >> subY) * ((frame.Width + subX) >> subX);
            current[plane] = new short[size];
            previous[plane] = new short[size];
        }
        for (int stripe = 0; stripe * 32 < frame.Height; stripe++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            FillStripe(grain, frame, templates, current, stripe, minimum, maximum);
            // Chroma goes first, since its strength follows the luma samples without noise.
            for (int plane = planes - 1; plane >= 0; plane--) {
                if (!grain.Applies(plane)) continue;
                if (stripe > 0 && grain.Overlap) BlendRows(frame, plane, previous[plane], current[plane], minimum, maximum);
                AddStripe(grain, frame, plane, current[plane], scaling[plane], stripe, identityMatrix);
            }
            (current, previous) = (previous, current);
        }
    }

    /// <summary>White noise shaped by the auto-regressive filter, from which the blocks of a stripe are cut.</summary>
    private static short[] CreateTemplate(Parameters grain, int plane, OfficeAv1ReconstructedFrame frame, short[]? luma, int minimum, int maximum) {
        int subX = plane == 0 ? 0 : frame.SubsamplingX, subY = plane == 0 ? 0 : frame.SubsamplingY;
        int columns = subX == 1 ? 44 : GrainColumns, rows = subY == 1 ? 38 : GrainRows;
        var result = new short[rows * GrainColumns];
        if (!grain.Applies(plane)) return result;
        int random = grain.Seed ^ (plane == 0 ? 0 : plane == 1 ? 0xb524 : 0x49d8);
        int shift = 12 - frame.BitDepth + grain.ScaleShift;
        for (int y = 0; y < rows; y++)
            for (int x = 0; x < columns; x++) result[y * GrainColumns + x] = (short)Round2(GaussianSequence[NextRandom(ref random, 11)], shift);

        int[] coefficients = grain.Coefficients[plane];
        int lag = grain.Lag, positions = 2 * lag * (lag + 1);
        bool withLuma = plane > 0 && grain.Applies(0);
        for (int y = 3; y < rows; y++) {
            for (int x = 3; x < columns - 3; x++) {
                int sum = 0, at = y * GrainColumns + x;
                for (int position = 0, row = -lag, column = -lag; position < positions; position++) {
                    sum += result[at + row * GrainColumns + column] * coefficients[position];
                    if (++column > lag) { column = -lag; row++; }
                }
                if (withLuma) {
                    int average = 0, lumaAt = (((y - 3) << subY) + 3) * GrainColumns + ((x - 3) << subX) + 3;
                    for (int i = 0; i <= subY; i++)
                        for (int j = 0; j <= subX; j++) average += luma![lumaAt + i * GrainColumns + j];
                    sum += Round2(average, subX + subY) * coefficients[positions];
                }
                result[at] = (short)Clip(result[at] + Round2(sum, grain.CoefficientShift), minimum, maximum);
            }
        }
        return result;
    }

    /// <summary>The scaling per sample value, interpolated between its 256 entries for deeper samples.</summary>
    private static int[] CreateScaling(byte[] points, int bitDepth) {
        var table = new int[256];
        for (int x = 0; x < points[0]; x++) table[x] = points[1];
        for (int i = 0; i + 2 < points.Length; i += 2) {
            int width = points[i + 2] - points[i];
            int delta = (points[i + 3] - points[i + 1]) * ((65536 + (width >> 1)) / width);
            for (int x = 0; x < width; x++) table[points[i] + x] = points[i + 1] + ((x * delta + 32768) >> 16);
        }
        for (int x = points[points.Length - 2]; x < 256; x++) table[x] = points[points.Length - 1];
        int shift = bitDepth - 8;
        if (shift == 0) return table;
        var result = new int[256 << shift];
        for (int index = 0; index < result.Length; index++) {
            int x = index >> shift, rest = index - (x << shift);
            result[index] = x == 255 ? table[x] : table[x] + Round2((table[x + 1] - table[x]) * rest, shift);
        }
        return result;
    }

    /// <summary>Lays randomly cut blocks of 32 luma columns side by side; the two columns more of each blend into the next one.</summary>
    private static void FillStripe(Parameters grain, OfficeAv1ReconstructedFrame frame, short[][] templates, short[][] stripes, int stripe, int minimum, int maximum) {
        int random = grain.Seed ^ ((stripe * 37 + 178) & 255) << 8 ^ ((stripe * 173 + 105) & 255);
        for (int left = 0; left < frame.Width; left += 32) {
            int cut = NextRandom(ref random, 8), cutX = cut >> 4, cutY = cut & 15;
            for (int plane = 0; plane < stripes.Length; plane++) {
                if (!grain.Applies(plane)) continue;
                int subX = plane == 0 ? 0 : frame.SubsamplingX, subY = plane == 0 ? 0 : frame.SubsamplingY;
                int offset = (subY == 1 ? 6 + cutY : 9 + cutY * 2) * GrainColumns + (subX == 1 ? 6 + cutX : 9 + cutX * 2);
                int width = (frame.Width + subX) >> subX, start = left >> subX, columns = Math.Min(StripeRows >> subX, width - start);
                short[] template = templates[plane], target = stripes[plane];
                for (int y = 0; y < StripeRows >> subY; y++) {
                    int from = offset + y * GrainColumns, to = y * width + start, x = 0;
                    if (left > 0 && grain.Overlap)
                        for (; x < 2 >> subX && x < columns; x++) target[to + x] = Blend(target[to + x], template[from + x], x, subX, minimum, maximum);
                    for (; x < columns; x++) target[to + x] = template[from + x];
                }
            }
        }
    }

    private static void BlendRows(OfficeAv1ReconstructedFrame frame, int plane, short[] previous, short[] current, int minimum, int maximum) {
        int subX = plane == 0 ? 0 : frame.SubsamplingX, subY = plane == 0 ? 0 : frame.SubsamplingY, width = (frame.Width + subX) >> subX;
        for (int y = 0; y < 2 >> subY; y++) {
            int old = (y + (32 >> subY)) * width, at = y * width;
            for (int x = 0; x < width; x++) current[at + x] = Blend(previous[old + x], current[at + x], y, subY, minimum, maximum);
        }
    }

    private static short Blend(int old, int next, int position, int halved, int minimum, int maximum) =>
        (short)Clip(Round2(halved == 1 ? old * 23 + next * 22 : position == 0 ? old * 27 + next * 17 : old * 17 + next * 27, 5), minimum, maximum);

    private static void AddStripe(Parameters grain, OfficeAv1ReconstructedFrame frame, int plane, short[] noise, int[] scaling, int stripe, bool identityMatrix) {
        int subX = plane == 0 ? 0 : frame.SubsamplingX, subY = plane == 0 ? 0 : frame.SubsamplingY, depthShift = frame.BitDepth - 8;
        int width = (frame.Width + subX) >> subX, top = stripe * (32 >> subY), rows = Math.Min(32 >> subY, ((frame.Height + subY) >> subY) - top);
        int limit = (256 << depthShift) - 1, minimum = 0, maximum = limit;
        if (grain.RestrictedRange) {
            minimum = 16 << depthShift;
            maximum = (plane == 0 || identityMatrix ? 235 : 240) << depthShift;
        }
        ushort[] samples = frame.Samples(plane), luma = frame.Samples(0);
        int stride = frame.Stride(plane), lumaStride = frame.Stride(0), shift = grain.ScalingShift;
        int lumaWeight = grain.LumaWeight[plane], chromaWeight = grain.ChromaWeight[plane], offset = grain.Offset[plane] << depthShift;
        for (int y = 0; y < rows; y++) {
            int at = (top + y) * stride, noiseAt = y * width, lumaAt = ((top + y) << subY) * lumaStride;
            for (int x = 0; x < width; x++) {
                int original = samples[at + x], index = original;
                if (plane > 0) {
                    int lumaX = x << subX;
                    index = luma[lumaAt + lumaX];
                    if (subX == 1) index = (index + luma[lumaAt + Math.Min(lumaX + 1, frame.Width - 1)] + 1) >> 1;
                    if (!grain.ChromaFromLuma) index = Clip(((index * lumaWeight + original * chromaWeight) >> 6) + offset, 0, limit);
                }
                samples[at + x] = (ushort)Clip(original + Round2(scaling[index] * noise[noiseAt + x], shift), minimum, maximum);
            }
        }
    }

    private static void RestrictRange(OfficeAv1ReconstructedFrame frame, int plane, bool identityMatrix) {
        int depthShift = frame.BitDepth - 8, minimum = 16 << depthShift, maximum = (identityMatrix ? 235 : 240) << depthShift;
        ushort[] samples = frame.Samples(plane);
        for (int i = 0; i < samples.Length; i++) samples[i] = (ushort)Clip(samples[i], minimum, maximum);
    }

    private static int NextRandom(ref int state, int bits) {
        int bit = (state ^ state >> 1 ^ state >> 3 ^ state >> 12) & 1;
        state = state >> 1 | bit << 15;
        return state >> (16 - bits) & ((1 << bits) - 1);
    }

    private static int Round2(int value, int shift) => shift == 0 ? value : (value + (1 << (shift - 1))) >> shift;
    private static int Clip(int value, int minimum, int maximum) => value < minimum ? minimum : value > maximum ? maximum : value;
}
