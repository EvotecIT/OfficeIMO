#if NET
using System.Numerics;
#endif

namespace OfficeIMO.Drawing;

/// <summary>Orthonormal forward transforms that match the AV1 inverse transforms.</summary>
/// <remarks>
/// The output has the scale of dequantized AV1 coefficients before the size-dependent divisor: eight times the
/// orthonormal transform. Each lane performs the same additions and multiplications in the same order for every vector
/// width, so the result does not depend on the processor.
/// </remarks>
internal sealed class OfficeAv1ForwardTransform {
    private static readonly float[][] OddCosines = CreateOddCosines();
    private static readonly float[] Sine4 = CreateSine4(), Sine8 = CreateSine(8), Sine16 = CreateSine(16);
    private readonly float[] _first = new float[64 * 64], _second = new float[64 * 64];
    // Butterfly sums for 64, 32, 16, 8 and 4 rows of up to 64 columns.
    private readonly float[] _sums = new float[128 * 64];

    /// <summary>Writes min(32, width) by min(32, height) coefficients in row order.</summary>
    internal void Apply(int[] residual, int width, int height, int type, float[] coefficients) {
        bool flipX = type is 5 or 6 or 7 or 15, flipY = type is 4 or 6 or 8 or 14;
        for (int y = 0; y < height; y++) {
            int row = (flipY ? height - 1 - y : y) * width;
            if (flipX) {
                for (int x = 0; x < width; x++) _first[y * width + x] = residual[row + width - 1 - x];
            } else {
                for (int x = 0; x < width; x++) _first[y * width + x] = residual[row + x];
            }
        }
        int outWidth = Math.Min(32, width), outHeight = Math.Min(32, height);
        Columns(_first, _second, height, width, outHeight, OfficeAv1InverseTransform.ColKinds[type]);
        for (int y = 0; y < outHeight; y++)
            for (int x = 0; x < width; x++) _first[x * outHeight + y] = _second[y * width + x];
        Columns(_first, _second, width, outHeight, outWidth, OfficeAv1InverseTransform.RowKinds[type]);
        for (int x = 0; x < outWidth; x++)
            for (int y = 0; y < outHeight; y++) coefficients[y * outWidth + x] = _second[x * outHeight + y] * 8F;
    }

    /// <summary>Transforms every column of a count-row matrix; stride is the number of columns.</summary>
    private void Columns(float[] source, float[] target, int count, int stride, int keep, int kind) {
        if (kind == 2) {
            Array.Copy(source, target, keep * stride);
        } else if (kind == 1) {
            float[] matrix = count == 4 ? Sine4 : count == 8 ? Sine8 : Sine16;
            for (int k = 0; k < count; k++) {
                Scale(target, k * stride, source, 0, matrix[k * count], stride);
                for (int n = 1; n < count; n++) AddScaled(target, k * stride, source, n * stride, matrix[k * count + n], stride);
            }
        } else {
            Cosine(source, 0, target, count, stride, keep, 1, (float)Math.Sqrt(2D / count));
        }
    }

    // Even outputs are the half-size transform of the mirrored sums, odd outputs a matrix product of the differences.
    private void Cosine(float[] source, int offset, float[] target, int count, int stride, int keep, int step, float scale) {
        if (count == 1) {
            Scale(target, 0, source, offset, scale * 0.70710678F, stride);
            return;
        }
        int half = count / 2;
        int sums = 128 * stride - 2 * count * stride, differences = sums + half * stride;
        for (int n = 0; n < half; n++) {
            Butterfly(source, offset + n * stride, offset + (count - 1 - n) * stride, _sums, sums + n * stride, differences + n * stride, stride);
        }
        float[] matrix = OddCosines[Log2(count)];
        for (int k = 0; k < half; k++) {
            int row = (2 * k + 1) * step;
            if (row >= keep) break;
            Scale(target, row * stride, _sums, differences, matrix[k * half] * scale, stride);
            for (int n = 1; n < half; n++) AddScaled(target, row * stride, _sums, differences + n * stride, matrix[k * half + n] * scale, stride);
        }
        Cosine(_sums, sums, target, half, stride, keep, step * 2, scale);
    }

    private static void Butterfly(float[] source, int a, int b, float[] target, int sum, int difference, int count) {
        int i = 0;
#if NET
        for (; i <= count - Vector<float>.Count; i += Vector<float>.Count) {
            var x = new Vector<float>(source, a + i);
            var y = new Vector<float>(source, b + i);
            (x + y).CopyTo(target, sum + i);
            (x - y).CopyTo(target, difference + i);
        }
#endif
        for (; i < count; i++) {
            float x = source[a + i], y = source[b + i];
            target[sum + i] = x + y;
            target[difference + i] = x - y;
        }
    }

    private static void Scale(float[] target, int to, float[] source, int from, float factor, int count) {
        int i = 0;
#if NET
        for (; i <= count - Vector<float>.Count; i += Vector<float>.Count) (new Vector<float>(source, from + i) * factor).CopyTo(target, to + i);
#endif
        for (; i < count; i++) target[to + i] = source[from + i] * factor;
    }

    private static void AddScaled(float[] target, int to, float[] source, int from, float factor, int count) {
        int i = 0;
#if NET
        for (; i <= count - Vector<float>.Count; i += Vector<float>.Count) {
            (new Vector<float>(target, to + i) + new Vector<float>(source, from + i) * factor).CopyTo(target, to + i);
        }
#endif
        for (; i < count; i++) {
            float product = source[from + i] * factor;
            target[to + i] += product;
        }
    }

    private static float[][] CreateOddCosines() {
        var result = new float[7][];
        for (int bits = 1; bits <= 6; bits++) {
            int count = 1 << bits, half = count / 2;
            result[bits] = new float[half * half];
            for (int k = 0; k < half; k++)
                for (int n = 0; n < half; n++) result[bits][k * half + n] = (float)Math.Cos(Math.PI * (2 * n + 1) * (2 * k + 1) / (2D * count));
        }
        return result;
    }

    private static float[] CreateSine4() {
        var result = new float[16];
        for (int k = 0; k < 4; k++)
            for (int n = 0; n < 4; n++) result[k * 4 + n] = (float)(2D / 3D * Math.Sin(Math.PI * (n + 1) * (2 * k + 1) / 9D));
        return result;
    }

    private static float[] CreateSine(int count) {
        var result = new float[count * count];
        for (int k = 0; k < count; k++)
            for (int n = 0; n < count; n++) result[k * count + n] = (float)(Math.Sqrt(2D / count) * Math.Sin(Math.PI * (2 * n + 1) * (2 * k + 1) / (4D * count)));
        return result;
    }

    private static int Log2(int value) { int n = 0; while ((value >>= 1) != 0) n++; return n; }
}
