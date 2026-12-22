#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;

namespace OfficeIMO.Drawing;

internal static partial class OfficeRasterResampler {
    // Channel values stay below 256 and each sum takes at most nine single-precision roundings, so a
    // float result is within 0.00014 of the exact one. Values this close to a half are left to the
    // double-precision path, and every other value rounds to the same byte.
    private const float BilinearHalfwayGuard = 0.4995F;
    private const ulong AlphaPair = 0xFF000000FF000000UL;

    /// <summary>
    /// Writes one part of a bilinear row with the results of the portable per-pixel loop. Pixels between four opaque
    /// sources use single precision; the rest, and any too close to a rounding boundary, use double precision.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static void ResampleBilinearPixelsVector(ReadOnlySpan<byte> top, ReadOnlySpan<byte> bottom, BilinearAxis columns,
        double ty, double inverseTy, bool exact, Span<byte> output, int x, int end) {
        ref byte topRow = ref MemoryMarshal.GetReference(top);
        ref byte bottomRow = ref MemoryMarshal.GetReference(bottom);
        ref uint target = ref Unsafe.As<byte, uint>(ref MemoryMarshal.GetReference(output));
        ref int first = ref MemoryMarshal.GetArrayDataReference(columns.First);
        ref int second = ref MemoryMarshal.GetArrayDataReference(columns.Second);
        ref double fraction = ref MemoryMarshal.GetArrayDataReference(columns.Fraction);
        ref double inverseFraction = ref MemoryMarshal.GetArrayDataReference(columns.InverseFraction);
        Vector128<float> topWeight = Vector128.Create((float)inverseTy);
        Vector128<float> bottomWeight = Vector128.Create((float)ty);
        // Adding 1.5 * 2^23 leaves the value, rounded half to even, in the low mantissa bits.
        Vector128<float> roundingBias = Vector128.Create(12582912F);
        // With weights that are multiples of 1/256 every float step is exact, halves included.
        Vector128<float> guard = Vector128.Create(exact ? 1F : BilinearHalfwayGuard);
        for (; x < end; x++) {
            int left = Unsafe.Add(ref first, x);
            int right = Unsafe.Add(ref second, x);
            // Pairing pixels in general registers starts every iteration with a fresh vector; inserting
            // four elements one by one makes each iteration wait for the previous one on Arm64.
            ulong leftPixels = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref topRow, left)) |
                ((ulong)Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref bottomRow, left)) << 32);
            ulong rightPixels = Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref topRow, right)) |
                ((ulong)Unsafe.ReadUnaligned<uint>(ref Unsafe.Add(ref bottomRow, right)) << 32);
            if ((leftPixels & rightPixels & AlphaPair) != AlphaPair) {
                Unsafe.Add(ref target, x) = ((leftPixels | rightPixels) & AlphaPair) == 0 ? 0U : BlendBilinearPixel(
                    leftPixels, rightPixels, Unsafe.Add(ref fraction, x), Unsafe.Add(ref inverseFraction, x), ty, inverseTy);
                continue;
            }
            Vector128<ushort> leftPair = Vector128.WidenLower(Vector128.CreateScalar(leftPixels).AsByte());
            Vector128<ushort> rightPair = Vector128.WidenLower(Vector128.CreateScalar(rightPixels).AsByte());
            Vector128<float> leftValue = ToSingle(Vector128.WidenLower(leftPair)) * topWeight +
                ToSingle(Vector128.WidenUpper(leftPair)) * bottomWeight;
            Vector128<float> rightValue = ToSingle(Vector128.WidenLower(rightPair)) * topWeight +
                ToSingle(Vector128.WidenUpper(rightPair)) * bottomWeight;
            Vector128<float> value = leftValue * Vector128.Create((float)Unsafe.Add(ref inverseFraction, x)) +
                rightValue * Vector128.Create((float)Unsafe.Add(ref fraction, x));
            Vector128<float> biased = value + roundingBias;
            if (Vector128.GreaterThanAny(Vector128.Abs(value - (biased - roundingBias)), guard)) {
                Unsafe.Add(ref target, x) = BlendBilinearPixel(
                    leftPixels, rightPixels, Unsafe.Add(ref fraction, x), Unsafe.Add(ref inverseFraction, x), ty, inverseTy);
                continue;
            }
            // Opaque sources stay opaque: the weights sum to one, so alpha rounds to 255.
            Unsafe.Add(ref target, x) = PackLowBytes(biased.AsUInt32());
        }
    }

    // The portable loop's products and sums in the same order: color times alpha times weight, added left to
    // right and divided by the interpolated alpha. The alpha lane is multiplied and divided by one instead.
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static uint BlendBilinearPixel(ulong leftPixels, ulong rightPixels, double tx, double inverseTx, double ty, double inverseTy) {
        Vector128<ushort> leftPair = Vector128.WidenLower(Vector128.CreateScalar(leftPixels).AsByte());
        Vector128<ushort> rightPair = Vector128.WidenLower(Vector128.CreateScalar(rightPixels).AsByte());
        Vector128<double> low = Vector128<double>.Zero;
        Vector128<double> high = Vector128<double>.Zero;
        AddWeighted(Vector128.WidenLower(leftPair), (uint)leftPixels >> 24, inverseTx * inverseTy, ref low, ref high);
        AddWeighted(Vector128.WidenLower(rightPair), (uint)rightPixels >> 24, tx * inverseTy, ref low, ref high);
        AddWeighted(Vector128.WidenUpper(leftPair), (uint)(leftPixels >> 56), inverseTx * ty, ref low, ref high);
        AddWeighted(Vector128.WidenUpper(rightPair), (uint)(rightPixels >> 56), tx * ty, ref low, ref high);
        double alpha = high.GetElement(1);
        if (alpha <= 0D) return 0U;
        // Adding 1.5 * 2^52 rounds half to even, as Math.Round does, and leaves the integer in the low bits.
        Vector128<double> roundingBias = Vector128.Create(6755399441055744D);
        Vector128<double> redGreen = low / Vector128.Create(alpha) + roundingBias;
        Vector128<double> blueAlpha = high / Vector128.Create(alpha, 1D) + roundingBias;
        return PackLowBytes(Vector128.Narrow(redGreen.AsUInt64(), blueAlpha.AsUInt64()));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void AddWeighted(Vector128<uint> channels, uint alpha, double weight, ref Vector128<double> low, ref Vector128<double> high) {
        // The products stay below 2^16, so single precision only carries them exactly to double.
        Vector128<float> premultiplied = ToSingle(channels * Vector128.Create(alpha).WithElement(3, 1U));
        (Vector128<double> redGreen, Vector128<double> blueAlpha) = Vector128.Widen(premultiplied);
        low += redGreen * Vector128.Create(weight);
        high += blueAlpha * Vector128.Create(weight);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static uint PackLowBytes(Vector128<uint> channels) {
        Vector128<ushort> narrowed = Vector128.Narrow(channels & Vector128.Create(0xFFU), Vector128<uint>.Zero);
        return Vector128.Narrow(narrowed, narrowed).AsUInt32().ToScalar();
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<float> ToSingle(Vector128<uint> value) => Vector128.ConvertToSingle(value.AsInt32());
}
#endif
