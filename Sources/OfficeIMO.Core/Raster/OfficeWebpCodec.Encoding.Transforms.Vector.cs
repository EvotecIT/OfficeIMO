#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;

namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    /// <summary>
    /// Writes the residuals of four pixels at a time for a run that has a row above and a pixel to its left.
    /// Returns how many pixels were written.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static int SubtractVp8lPredictionVector(uint[] pixels, int position, int width, int count, int mode,
        bool subtractGreen, uint[] residuals, int destination) {
        if (!Vector128.IsHardwareAccelerated || count < 4) return 0;
        // The run and its neighbours must lie inside the image before references replace indexing.
        _ = pixels.AsSpan(position - width - 1, width + 1 + count);
        _ = residuals.AsSpan(destination, count);
        ref uint current = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(pixels), position);
        ref uint above = ref Unsafe.Subtract(ref current, width);
        ref uint target = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(residuals), destination);
        Vector128<uint> greenMask = Vector128.Create(255U);
        int index = 0;
        for (; index <= count - 4; index += 4) {
            Vector128<uint> color = Vector128.LoadUnsafe(ref Unsafe.Add(ref current, index));
            Vector128<uint> left = Vector128.LoadUnsafe(ref Unsafe.Add(ref current, index - 1));
            Vector128<uint> top = Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index));
            Vector128<uint> topLeft = Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index - 1));
            Vector128<uint> topRight = Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index + 1));
            Vector128<uint> prediction = mode switch {
                0 => Vector128.Create(0xFF000000U),
                1 => left,
                2 => top,
                3 => topRight,
                4 => topLeft,
                5 => AverageArgb(AverageArgb(left, topRight), top),
                6 => AverageArgb(left, topLeft),
                7 => AverageArgb(left, top),
                8 => AverageArgb(topLeft, top),
                9 => AverageArgb(top, topRight),
                10 => AverageArgb(AverageArgb(left, topLeft), AverageArgb(top, topRight)),
                11 => SelectArgb(left, top, topLeft),
                12 => GradientArgb(left, top, topLeft),
                13 => HalfGradientArgb(AverageArgb(left, top), topLeft),
                _ => Vector128<uint>.Zero
            };
            Vector128<byte> residual = color.AsByte() - prediction.AsByte();
            if (subtractGreen) {
                Vector128<uint> green = (residual.AsUInt32() >> 8) & greenMask;
                residual -= (green | green << 16).AsByte();
            }
            residual.AsUInt32().StoreUnsafe(ref Unsafe.Add(ref target, index));
        }
        return index;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<uint> AverageArgb(Vector128<uint> first, Vector128<uint> second) =>
        (first & second) + (((first ^ second) & Vector128.Create(0xFEFEFEFEU)) >> 1);

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<uint> SelectArgb(Vector128<uint> left, Vector128<uint> top, Vector128<uint> topLeft) =>
        Vector128.ConditionalSelect(
            Vector128.LessThan(ChannelDistance(top, topLeft), ChannelDistance(left, topLeft)).AsUInt32(), left, top);

    // Sum of the four absolute channel differences of each pixel.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<int> ChannelDistance(Vector128<uint> first, Vector128<uint> second) {
        Vector128<uint> difference = (Vector128.Max(first.AsByte(), second.AsByte()) -
            Vector128.Min(first.AsByte(), second.AsByte())).AsUInt32();
        Vector128<uint> lanes = Vector128.Create(0x00FF00FFU);
        Vector128<uint> pairs = (difference & lanes) + ((difference >> 8) & lanes);
        return ((pairs & Vector128.Create(0xFFFFU)) + (pairs >> 16)).AsInt32();
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<uint> GradientArgb(Vector128<uint> left, Vector128<uint> top, Vector128<uint> topLeft) {
        Vector128<short> lower = Vector128.WidenLower(left.AsByte()).AsInt16() +
            Vector128.WidenLower(top.AsByte()).AsInt16() - Vector128.WidenLower(topLeft.AsByte()).AsInt16();
        Vector128<short> upper = Vector128.WidenUpper(left.AsByte()).AsInt16() +
            Vector128.WidenUpper(top.AsByte()).AsInt16() - Vector128.WidenUpper(topLeft.AsByte()).AsInt16();
        return NarrowClampedChannels(lower, upper);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<uint> HalfGradientArgb(Vector128<uint> average, Vector128<uint> topLeft) {
        return NarrowClampedChannels(
            HalfStep(Vector128.WidenLower(average.AsByte()).AsInt16(), Vector128.WidenLower(topLeft.AsByte()).AsInt16()),
            HalfStep(Vector128.WidenUpper(average.AsByte()).AsInt16(), Vector128.WidenUpper(topLeft.AsByte()).AsInt16()));

        // Adding the sign bit first makes the shift truncate toward zero, as the format requires.
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        static Vector128<short> HalfStep(Vector128<short> average, Vector128<short> topLeft) {
            Vector128<short> difference = average - topLeft;
            return average + Vector128.ShiftRightArithmetic(difference - Vector128.ShiftRightArithmetic(difference, 15), 1);
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<uint> NarrowClampedChannels(Vector128<short> lower, Vector128<short> upper) {
        Vector128<short> maximum = Vector128.Create((short)255);
        lower = Vector128.Min(Vector128.Max(lower, Vector128<short>.Zero), maximum);
        upper = Vector128.Min(Vector128.Max(upper, Vector128<short>.Zero), maximum);
        return Vector128.Narrow(lower.AsUInt16(), upper.AsUInt16()).AsUInt32();
    }
}
#endif
