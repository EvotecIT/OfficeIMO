#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;

namespace OfficeIMO.Drawing;

internal static partial class OfficePngReader {
    // Cross-platform form of the RGBA8 filters for hosts without SSSE3 (for example
    // Arm64). Each pixel is one 32-bit word; byte lanes never carry into each other.
    private static void UnfilterRgba8Portable(Span<byte> current, ReadOnlySpan<byte> previous, int filter,
        CancellationToken cancellationToken) {
        switch (filter) {
            case 0:
                return;
            case 1:
                UnfilterSubPortable(current, 4, cancellationToken);
                return;
            case 2:
                UnfilterUpPortable(current, previous, cancellationToken);
                return;
            case 3:
                UnfilterRgbaAveragePortable(current, previous, cancellationToken);
                return;
            case 4:
                UnfilterPaethPortable(current, previous, 4, cancellationToken);
                return;
            default:
                throw new InvalidDataException("Unsupported PNG filter.");
        }
    }

    // Adds four independent bytes modulo 256.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static uint AddBytes(uint left, uint right) =>
        ((left & 0x7F7F7F7FU) + (right & 0x7F7F7F7FU)) ^ ((left ^ right) & 0x80808080U);

    private static void UnfilterSubPortable(Span<byte> current, int pixelBytes, CancellationToken cancellationToken) {
        for (int start = pixelBytes; start < current.Length; start += 4096) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRowPrediction.AddLeft(current, start, Math.Min(current.Length, start + 4096), pixelBytes);
        }
    }

    private static void UnfilterUpPortable(Span<byte> current, ReadOnlySpan<byte> previous,
        CancellationToken cancellationToken) {
        ref byte data = ref MemoryMarshal.GetReference(current);
        ref byte above = ref MemoryMarshal.GetReference(previous);
        int index = 0;
        for (; index <= current.Length - 16; index += 16) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            var sum = Vector128.LoadUnsafe(ref data, (nuint)index) + Vector128.LoadUnsafe(ref above, (nuint)index);
            sum.StoreUnsafe(ref data, (nuint)index);
        }
        for (; index < current.Length; index++) {
            current[index] = unchecked((byte)(current[index] + previous[index]));
        }
    }

    private static void UnfilterRgbaAveragePortable(Span<byte> current, ReadOnlySpan<byte> previous,
        CancellationToken cancellationToken) {
        Span<uint> pixels = MemoryMarshal.Cast<byte, uint>(current);
        ReadOnlySpan<uint> abovePixels = MemoryMarshal.Cast<byte, uint>(previous);
        uint left = 0;
        for (int index = 0; index < pixels.Length; index++) {
            if ((index & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            uint above = abovePixels[index];
            // Per-byte floor((left + above) / 2) without carries between bytes.
            uint prediction = (left & above) + (((left ^ above) & 0xFEFEFEFEU) >> 1);
            left = AddBytes(pixels[index], prediction);
            pixels[index] = left;
        }
    }

    // Each pixel occupies the low byte of four 16-bit lanes, so reconstructed bytes stay in the
    // register that predicts the next pixel. Pixels are three or four bytes; both spans hold whole pixels.
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static void UnfilterPaethPortable(Span<byte> current, ReadOnlySpan<byte> previous, int pixelBytes,
        CancellationToken cancellationToken) {
        if (System.Runtime.Intrinsics.Arm.AdvSimd.Arm64.IsSupported) {
            UnfilterPaethArm(current, previous, pixelBytes, cancellationToken);
            return;
        }
        ref byte data = ref MemoryMarshal.GetReference(current);
        ref byte aboveData = ref MemoryMarshal.GetReference(previous);
        var left = Vector128<short>.Zero;
        var upperLeft = Vector128<short>.Zero;
        for (int start = 0; start < current.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int end = start + Math.Min(1024 * pixelBytes, current.Length - start);
            for (int index = start; index < end; index += pixelBytes) {
                var above = WidenPixel(ReadPixel(ref Unsafe.Add(ref aboveData, index), pixelBytes));
                var residual = WidenPixel(ReadPixel(ref Unsafe.Add(ref data, index), pixelBytes));
                // Same selection as the SSE path: high below the low threshold, low above
                // the high threshold, the diagonal between them, with PNG's tie order.
                var low = Vector128.Min(left, above);
                var high = Vector128.Max(left, above);
                var threshold = upperLeft + upperLeft + upperLeft - above - left;
                var aboveLow = Vector128.GreaterThan(threshold, low);
                var belowHigh = Vector128.GreaterThan(high, threshold);
                var prediction = Vector128.ConditionalSelect(belowHigh,
                    Vector128.ConditionalSelect(aboveLow, upperLeft, high), low);
                // Both high bytes are zero, so a bytewise sum is the low byte modulo 256.
                left = (residual.AsByte() + prediction.AsByte()).AsInt16();
                upperLeft = above;
                uint value = Vector128.Narrow(left, left).AsUInt32().ToScalar();
                ref byte target = ref Unsafe.Add(ref data, index);
                if (pixelBytes == 4) {
                    Unsafe.WriteUnaligned(ref target, value);
                } else {
                    Unsafe.WriteUnaligned(ref target, (ushort)value);
                    Unsafe.Add(ref target, 2) = (byte)(value >> 16);
                }
            }
            start = end;
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static uint ReadPixel(ref byte pixel, int pixelBytes) => pixelBytes == 4
        ? Unsafe.ReadUnaligned<uint>(ref pixel)
        : Unsafe.ReadUnaligned<ushort>(ref pixel) | ((uint)Unsafe.Add(ref pixel, 2) << 16);

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<short> WidenPixel(uint pixel) =>
        Vector128.WidenLower(Vector128.CreateScalar(pixel).AsByte()).AsInt16();
}
#endif
