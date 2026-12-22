#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Drawing;

/// <summary>Left-pixel prediction modulo 256, shared by the PNG Sub filter and the TIFF horizontal predictor.</summary>
internal static class OfficeRowPrediction {
    /// <summary>Writes each byte in <c>[start, end)</c> minus the byte one pixel to its left into another buffer.</summary>
    internal static void SubtractLeft(byte[] source, byte[] destination, int start, int end, int pixelBytes) {
        int index = start;
#if NET8_0_OR_GREATER
        ReadOnlySpan<byte> left = source.AsSpan(start - pixelBytes, end - start);
        ReadOnlySpan<byte> current = source.AsSpan(start, end - start);
        Span<byte> output = destination.AsSpan(start, end - start);
        for (; index <= end - 16; index += 16) {
            Vector128<byte> difference = Vector128.Create(current.Slice(index - start, 16)) - Vector128.Create(left.Slice(index - start, 16));
            difference.CopyTo(output.Slice(index - start, 16));
        }
#endif
        for (; index < end; index++) {
            destination[index] = unchecked((byte)(source[index] - source[index - pixelBytes]));
        }
    }

    /// <summary>
    /// Adds to each byte in <c>[start, end)</c> the already restored byte one pixel to its left, modulo 256.
    /// The pixel before <paramref name="start"/> must be inside the row.
    /// </summary>
    internal static void AddLeft(byte[] data, int start, int end, int pixelBytes) {
#if NET8_0_OR_GREATER
        AddLeft(data.AsSpan(), start, end, pixelBytes);
#else
        for (int index = start; index < end; index++) {
            data[index] = unchecked((byte)(data[index] + data[index - pixelBytes]));
        }
#endif
    }

#if NET8_0_OR_GREATER
    internal static void AddLeft(Span<byte> data, int start, int end, int pixelBytes) {
        if (end - start >= 16 && Vector128.IsHardwareAccelerated) {
            if (pixelBytes == 4) start = AddLeftFour(data.Slice(start - 4, end - start + 4)) + start;
            else if (pixelBytes == 3) start = AddLeftThree(data.Slice(start - 3, end - start + 3)) + start;
        }
        for (int index = start; index < end; index++) {
            data[index] = unchecked((byte)(data[index] + data[index - pixelBytes]));
        }
    }

    // Both forms take the row from the pixel before the first one to restore and return how many
    // bytes they restored. Every step is a prefix sum inside sixteen bytes plus the last restored pixel.
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static int AddLeftFour(Span<byte> row) {
        ref byte first = ref Unsafe.Add(ref MemoryMarshal.GetReference(row), 4);
        int count = row.Length - 4;
        Vector128<byte> carry = Vector128.Create(MemoryMarshal.Read<uint>(row)).AsByte();
        int index = 0;
        for (; index <= count - 16; index += 16) {
            Vector128<byte> value = Vector128.LoadUnsafe(ref first, (nuint)index);
            // Shuffle writes zero for an index outside the vector, so these move pixels towards the end.
            value += Vector128.Shuffle(value.AsUInt32(), Vector128.Create(4U, 0, 1, 2)).AsByte();
            value += Vector128.Shuffle(value.AsUInt32(), Vector128.Create(4U, 4, 0, 1)).AsByte();
            value += carry;
            value.StoreUnsafe(ref first, (nuint)index);
            carry = Vector128.Shuffle(value.AsUInt32(), Vector128.Create(3U)).AsByte();
        }
        return index;
    }

    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static int AddLeftThree(Span<byte> row) {
        ref byte first = ref Unsafe.Add(ref MemoryMarshal.GetReference(row), 3);
        int count = row.Length - 3;
        Vector128<byte> carry = Vector128.Shuffle(
            Vector128.CreateScalar(row[0] | ((uint)row[1] << 8) | ((uint)row[2] << 16)).AsByte(),
            Vector128.Create((byte)0, 1, 2, 0, 1, 2, 0, 1, 2, 0, 1, 2, 0, 1, 2, 0));
        int index = 0;
        for (; index <= count - 16; index += 16) {
            Vector128<byte> value = Vector128.LoadUnsafe(ref first, (nuint)index);
            value += Vector128.Shuffle(value, Vector128.Create((byte)16, 16, 16, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12));
            value += Vector128.Shuffle(value, Vector128.Create((byte)16, 16, 16, 16, 16, 16, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9));
            value += Vector128.Shuffle(value, Vector128.Create((byte)16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 0, 1, 2, 3));
            value += carry;
            value.StoreUnsafe(ref first, (nuint)index);
            // The byte three to the left of the next block's first byte is byte 13 of this one.
            carry = Vector128.Shuffle(value, Vector128.Create((byte)13, 14, 15, 13, 14, 15, 13, 14, 15, 13, 14, 15, 13, 14, 15, 13));
        }
        return index;
    }
#endif
}
