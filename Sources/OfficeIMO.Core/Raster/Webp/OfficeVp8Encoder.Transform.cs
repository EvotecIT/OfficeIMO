#if NET10_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    // RFC 6386 section 14.3 reconstructs a 4x4 block as X = A^T * Y * A / 8, where the rows of A are
    // (1, 1, 1, 1), (c, s, -s, -c), (1, -1, -1, 1) and (s, -c, c, -s), with c = sqrt(2) * cos(pi / 8) and
    // s = sqrt(2) * sin(pi / 8). The rows are orthogonal with squared length 4, so the exact forward transform
    // is Y = A * X * A^T / 2. Coefficient Y[v, u] is stored at 4 * v + u, matching the decoder's layout.
    // Both constants carry 12 fractional bits. Columns come first and keep 3 of them for the rows.
    private const int CosineBasis = 5352, SineBasis = 2217, UnitBasis = 4096;

    /// <summary>Transforms the difference between a source block and its prediction.</summary>
    internal static void ForwardTransform(byte[] source, int position, int stride, byte[] predicted, int predictedAt, int predictedStride,
        int[] coefficients, int offset) {
#if NET10_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            ForwardTransformVector(source.AsSpan(position, 3 * stride + 4), stride,
                predicted.AsSpan(predictedAt, 3 * predictedStride + 4), predictedStride, coefficients.AsSpan(offset, 16));
            return;
        }
#endif
        for (int column = 0; column < 4; column++) {
            int at = position + column, from = predictedAt + column;
            int x0 = source[at] - predicted[from], x1 = source[at + stride] - predicted[from + predictedStride];
            int x2 = source[at + 2 * stride] - predicted[from + 2 * predictedStride];
            int x3 = source[at + 3 * stride] - predicted[from + 3 * predictedStride];
            int outer = x0 + x3, inner = x1 + x2, outerDifference = x0 - x3, innerDifference = x1 - x2;
            coefficients[offset + column] = (outer + inner) << 3;
            coefficients[offset + 4 + column] = (CosineBasis * outerDifference + SineBasis * innerDifference + 256) >> 9;
            coefficients[offset + 8 + column] = (outer - inner) << 3;
            coefficients[offset + 12 + column] = (SineBasis * outerDifference - CosineBasis * innerDifference + 256) >> 9;
        }
        for (int row = 0; row < 4; row++) {
            int at = offset + row * 4;
            int x0 = coefficients[at], x1 = coefficients[at + 1], x2 = coefficients[at + 2], x3 = coefficients[at + 3];
            int outer = x0 + x3, inner = x1 + x2, outerDifference = x0 - x3, innerDifference = x1 - x2;
            coefficients[at] = (UnitBasis * (outer + inner) + 32768) >> 16;
            coefficients[at + 1] = (CosineBasis * outerDifference + SineBasis * innerDifference + 32768) >> 16;
            coefficients[at + 2] = (UnitBasis * (outer - inner) + 32768) >> 16;
            coefficients[at + 3] = (SineBasis * outerDifference - CosineBasis * innerDifference + 32768) >> 16;
        }
    }

#if NET10_0_OR_GREATER
    private static void ForwardTransformVector(ReadOnlySpan<byte> source, int stride, ReadOnlySpan<byte> predicted, int predictedStride,
        Span<int> coefficients) {
        Vector128<int> x0 = Difference(source, predicted, 0, 0);
        Vector128<int> x1 = Difference(source, predicted, stride, predictedStride);
        Vector128<int> x2 = Difference(source, predicted, 2 * stride, 2 * predictedStride);
        Vector128<int> x3 = Difference(source, predicted, 3 * stride, 3 * predictedStride);
        Vector128<int> outer = x0 + x3, inner = x1 + x2, outerDifference = x0 - x3, innerDifference = x1 - x2;
        Vector128<int> half = Vector128.Create(256);
        ref int output = ref MemoryMarshal.GetReference(coefficients);
        TransformRow((outer + inner) << 3).StoreUnsafe(ref output);
        TransformRow((outerDifference * CosineBasis + innerDifference * SineBasis + half) >> 9).StoreUnsafe(ref output, 4);
        TransformRow((outer - inner) << 3).StoreUnsafe(ref output, 8);
        TransformRow((outerDifference * SineBasis - innerDifference * CosineBasis + half) >> 9).StoreUnsafe(ref output, 12);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<int> TransformRow(Vector128<int> row) =>
        (Vector128.Create(UnitBasis, CosineBasis, UnitBasis, SineBasis) * Vector128.Shuffle(row, Vector128.Create(0)) +
         Vector128.Create(UnitBasis, SineBasis, -UnitBasis, -CosineBasis) * Vector128.Shuffle(row, Vector128.Create(1)) +
         Vector128.Create(UnitBasis, -SineBasis, -UnitBasis, CosineBasis) * Vector128.Shuffle(row, Vector128.Create(2)) +
         Vector128.Create(UnitBasis, -CosineBasis, UnitBasis, -SineBasis) * Vector128.Shuffle(row, Vector128.Create(3)) +
         Vector128.Create(32768)) >> 16;

    // The spans reach to the end of the last row.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<int> Difference(ReadOnlySpan<byte> source, ReadOnlySpan<byte> predicted, int sourceAt, int predictedAt) =>
        LoadPixels(source, sourceAt) - LoadPixels(predicted, predictedAt);

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<int> LoadPixels(ReadOnlySpan<byte> pixels, int at) =>
        Vector128.WidenLower(Vector128.WidenLower(Vector128.CreateScalar(
            Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref MemoryMarshal.GetReference(pixels), at))).AsByte())).AsInt32();
#endif

    /// <summary>Transforms the first coefficients of a macroblock's 16 blocks; the decoder's inverse divides by 8.</summary>
    private static void ForwardWalshTransform(int[] blocks, int[] coefficients) {
        for (int row = 0; row < 4; row++) {
            int at = row * 64;
            int x0 = blocks[at], x1 = blocks[at + 16], x2 = blocks[at + 32], x3 = blocks[at + 48];
            int outer = x0 + x3, inner = x1 + x2, outerDifference = x0 - x3, innerDifference = x1 - x2;
            coefficients[row * 4] = outer + inner;
            coefficients[row * 4 + 1] = outerDifference + innerDifference;
            coefficients[row * 4 + 2] = outer - inner;
            coefficients[row * 4 + 3] = outerDifference - innerDifference;
        }
        for (int column = 0; column < 4; column++) {
            int x0 = coefficients[column], x1 = coefficients[column + 4], x2 = coefficients[column + 8], x3 = coefficients[column + 12];
            int outer = x0 + x3, inner = x1 + x2, outerDifference = x0 - x3, innerDifference = x1 - x2;
            coefficients[column] = (outer + inner + 1) >> 1;
            coefficients[column + 4] = (outerDifference + innerDifference + 1) >> 1;
            coefficients[column + 8] = (outer - inner + 1) >> 1;
            coefficients[column + 12] = (outerDifference - innerDifference + 1) >> 1;
        }
    }
}
