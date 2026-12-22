#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
using System.Runtime.Intrinsics.X86;

namespace OfficeIMO.Drawing;

internal static partial class OfficePngReader {
    // Rows are reconstructed where they were inflated; the row above keeps its restored bytes.
    private static void DecodeRgbScanlines(PngPayload payload, OfficeRasterImage result,
        CancellationToken cancellationToken) {
        int stride = payload.Stride;
        var zeroRow = new byte[stride];
        for (int y = 0; y < payload.Height; y++) {
            int filterOffset = y * (stride + 1);
            Span<byte> current = payload.Scanlines.AsSpan(filterOffset + 1, stride);
            ReadOnlySpan<byte> previous = y == 0 ? zeroRow : payload.Scanlines.AsSpan(filterOffset - stride, stride);
            cancellationToken.ThrowIfCancellationRequested();
            switch (payload.Scanlines[filterOffset]) {
                case 0:
                    break;
                case 1:
                    UnfilterSubPortable(current, 3, cancellationToken);
                    break;
                case 2:
                    UnfilterUpPortable(current, previous, cancellationToken);
                    break;
                case 3:
                    if (Sse2.IsSupported) UnfilterRgbAverage(current, previous, cancellationToken);
                    else UnfilterRgbAveragePortable(current, previous, cancellationToken);
                    break;
                case 4:
                    UnfilterPaethPortable(current, previous, 3, cancellationToken);
                    break;
                default:
                    throw new InvalidDataException("Unsupported PNG filter.");
            }
            ExpandRgb8Row(payload.Scanlines, filterOffset + 1, result.PixelBuffer, y * payload.Width * 4, payload.Width, cancellationToken);
        }
    }

    private static void UnfilterRgbAveragePortable(Span<byte> current, ReadOnlySpan<byte> previous,
        CancellationToken cancellationToken) {
        int red = 0, green = 0, blue = 0;
        previous = previous.Slice(0, current.Length);
        for (int index = 0; index + 2 < current.Length; index += 3) {
            if (index % 3072 == 0) cancellationToken.ThrowIfCancellationRequested();
            red = (byte)(current[index] + ((red + previous[index]) >> 1));
            green = (byte)(current[index + 1] + ((green + previous[index + 1]) >> 1));
            blue = (byte)(current[index + 2] + ((blue + previous[index + 2]) >> 1));
            current[index] = (byte)red;
            current[index + 1] = (byte)green;
            current[index + 2] = (byte)blue;
        }
    }

    // The three channels depend on the previous pixel independently. Reads and
    // writes touch exactly three bytes, including the last pixel of a row.
    private static void UnfilterRgbAverage(Span<byte> current, ReadOnlySpan<byte> previous,
        CancellationToken cancellationToken) {
        ref byte data = ref MemoryMarshal.GetReference(current);
        ref byte upper = ref MemoryMarshal.GetReference(previous);
        var left = Vector128<byte>.Zero;
        var one = Vector128.Create((byte)1);
        for (int blockStart = 0; blockStart < current.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            // Whole pixels keep each cancellation interval within 3072 bytes.
            int blockEnd = blockStart + Math.Min(3072, current.Length - blockStart);
            for (int index = blockStart; index < blockEnd; index += 3) {
                var above = ReadRgbPixel(ref Unsafe.Add(ref upper, index));
                // PAVG rounds up; removing the odd-sum bit retains PNG's floor.
                var prediction = Sse2.Subtract(Sse2.Average(left, above),
                    Sse2.And(Sse2.Xor(left, above), one));
                left = Sse2.Add(ReadRgbPixel(ref Unsafe.Add(ref data, index)), prediction);
                WriteRgbPixel(ref Unsafe.Add(ref data, index), left);
            }
            blockStart = blockEnd;
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> ReadRgbPixel(ref byte pixel) =>
        Vector128.CreateScalar((uint)Unsafe.ReadUnaligned<ushort>(ref pixel)
            | ((uint)Unsafe.Add(ref pixel, 2) << 16)).AsByte();

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void WriteRgbPixel(ref byte pixel, Vector128<byte> value) {
        uint channels = value.AsUInt32().ToScalar();
        Unsafe.WriteUnaligned(ref pixel, (ushort)channels);
        Unsafe.Add(ref pixel, 2) = (byte)(channels >> 16);
    }
}
#endif
