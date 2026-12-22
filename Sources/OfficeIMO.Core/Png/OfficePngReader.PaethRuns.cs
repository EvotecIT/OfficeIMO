#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
using System.Runtime.Intrinsics.Arm;

namespace OfficeIMO.Drawing;

internal static partial class OfficePngReader {
    /// <summary>
    /// Restores the pixels from <paramref name="index"/> for as long as each pixel above equals its left neighbour,
    /// and returns the first index left to restore. Where the row above is level, Paeth always picks the pixel to the
    /// left, so whole blocks become a running sum with no dependency from pixel to pixel. Drawings, screenshots and
    /// transparent margins are mostly such runs. The first pixel of the row must be restored already.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int UnfilterPaethLevelRun(ref byte data, ref byte above, int index, int length, int pixelBytes) {
        if (index > length - 16 || !IsLevel(ref above, index, pixelBytes)) return index;
        uint previous = ReadPixel(ref Unsafe.Add(ref data, index - pixelBytes), pixelBytes);
        return pixelBytes == 4
            ? AddLevelRunFour(ref data, ref above, index, length, previous)
            : AddLevelRunThree(ref data, ref above, index, length, previous);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool IsLevel(ref byte above, int index, int pixelBytes) =>
        Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index)) == Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index - pixelBytes));

    private static int AddLevelRunFour(ref byte data, ref byte above, int index, int length, uint previous) {
        Vector128<byte> carry = Vector128.Create(previous).AsByte();
        do {
            Vector128<byte> value = Vector128.LoadUnsafe(ref Unsafe.Add(ref data, index));
            if (value == Vector128<byte>.Zero) {
                carry.StoreUnsafe(ref Unsafe.Add(ref data, index));
            } else {
                // Shuffle writes zero for an index outside the vector, so these move pixels towards the end.
                value += Vector128.Shuffle(value.AsUInt32(), Vector128.Create(4U, 0, 1, 2)).AsByte();
                value += Vector128.Shuffle(value.AsUInt32(), Vector128.Create(4U, 4, 0, 1)).AsByte();
                value += carry;
                value.StoreUnsafe(ref Unsafe.Add(ref data, index));
                carry = Vector128.Shuffle(value.AsUInt32(), Vector128.Create(3U)).AsByte();
            }
            index += 16;
        } while (index <= length - 16 && IsLevel(ref above, index, 4));
        return index;
    }

    // Four three-byte pixels a step; the last four loaded bytes belong to the next step and are not written.
    private static int AddLevelRunThree(ref byte data, ref byte above, int index, int length, uint previous) {
        Vector128<byte> repeat = Vector128.Create((byte)0, 1, 2, 0, 1, 2, 0, 1, 2, 0, 1, 2, 0, 1, 2, 0);
        Vector128<byte> carry = Vector128.Shuffle(Vector128.CreateScalar(previous).AsByte(), repeat);
        do {
            Vector128<byte> value = Vector128.LoadUnsafe(ref Unsafe.Add(ref data, index));
            value += Vector128.Shuffle(value, Vector128.Create((byte)16, 16, 16, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12));
            value += Vector128.Shuffle(value, Vector128.Create((byte)16, 16, 16, 16, 16, 16, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9));
            value += carry;
            WriteTwelve(ref Unsafe.Add(ref data, index), value);
            carry = Vector128.Shuffle(value, Vector128.Create((byte)9, 10, 11, 9, 10, 11, 9, 10, 11, 9, 10, 11, 9, 10, 11, 9));
            index += 12;
        } while (index <= length - 16 && IsLevel(ref above, index, 3));
        return index;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void WriteTwelve(ref byte target, Vector128<byte> value) {
        Unsafe.WriteUnaligned(ref target, value.AsUInt64().ToScalar());
        Unsafe.WriteUnaligned(ref Unsafe.Add(ref target, 8), value.AsUInt32().GetElement(2));
    }

    // The first pixel has nothing to its left, so Paeth reduces to the pixel above.
    private static void UnfilterPaethFirstPixel(Span<byte> current, ReadOnlySpan<byte> previous, int pixelBytes) {
        int count = Math.Min(pixelBytes, current.Length);
        for (int index = 0; index < count; index++) current[index] = unchecked((byte)(current[index] + previous[index]));
    }

    private static void UnfilterPaethArm(Span<byte> current, ReadOnlySpan<byte> previous, int pixelBytes,
        CancellationToken cancellationToken) {
        if (pixelBytes == 4) UnfilterPaethArmCore(current, previous, 4, cancellationToken);
        else UnfilterPaethArmCore(current, previous, 3, cancellationToken);
    }

    /// <summary>
    /// Paeth in blocks of four pixels. For a pixel above b and its left neighbour c, the choice depends on the pixel
    /// to the left only through three fixed thresholds: strictly between b and 3c - 2b the nearer of b and c wins,
    /// split at (3c - b) / 2, and anywhere else the left pixel wins. The thresholds and both sums with the residual
    /// are ready before the left pixel is, so the chain from pixel to pixel is two comparisons and two selections.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void UnfilterPaethArmCore(Span<byte> current, ReadOnlySpan<byte> previous, int pixelBytes,
        CancellationToken cancellationToken) {
        previous = previous.Slice(0, current.Length);
        ref byte data = ref MemoryMarshal.GetReference(current);
        ref byte above = ref MemoryMarshal.GetReference(previous);
        UnfilterPaethFirstPixel(current, previous, pixelBytes);
        // Three-byte pixels spread into four lanes each; the spare lane stays zero throughout.
        Vector128<byte> spread = Vector128.Create((byte)0, 1, 2, 16, 3, 4, 5, 16, 6, 7, 8, 16, 9, 10, 11, 16);
        Vector128<byte> gather = Vector128.Create((byte)0, 1, 2, 4, 5, 6, 8, 9, 10, 12, 13, 14, 16, 16, 16, 16);
        int blockBytes = 4 * pixelBytes;
        int nextCheck = 0;
        int index = pixelBytes;
        while (index <= current.Length - 16) {
            if (index >= nextCheck) {
                cancellationToken.ThrowIfCancellationRequested();
                nextCheck = index + 4096;
            }
            // A level run stops at the next check, so one long row still observes cancellation.
            index = UnfilterPaethLevelRun(ref data, ref above, index, Math.Min(current.Length, nextCheck + 16), pixelBytes);
            if (index > current.Length - 16) break;
            Vector64<short> left = WidenPixel(ReadPixel(ref Unsafe.Add(ref data, index - pixelBytes), pixelBytes)).GetLower();
            do {
                Vector128<byte> up = Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index));
                Vector128<byte> corner = Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index - pixelBytes));
                Vector128<byte> residual = Vector128.LoadUnsafe(ref Unsafe.Add(ref data, index));
                if (pixelBytes == 3) {
                    up = Vector128.Shuffle(up, spread);
                    corner = Vector128.Shuffle(corner, spread);
                    residual = Vector128.Shuffle(residual, spread);
                }
                Vector128<short> first = RestorePair(Vector128.WidenLower(up).AsInt16(), Vector128.WidenLower(corner).AsInt16(),
                    Vector128.WidenLower(residual).AsInt16(), ref left);
                Vector128<short> second = RestorePair(Vector128.WidenUpper(up).AsInt16(), Vector128.WidenUpper(corner).AsInt16(),
                    Vector128.WidenUpper(residual).AsInt16(), ref left);
                Vector128<byte> restored = AdvSimd.Arm64.UnzipEven(first.AsByte(), second.AsByte());
                if (pixelBytes == 4) restored.StoreUnsafe(ref Unsafe.Add(ref data, index));
                else WriteTwelve(ref Unsafe.Add(ref data, index), Vector128.Shuffle(restored, gather));
                index += blockBytes;
            } while (index <= current.Length - 16 && index < nextCheck && !IsLevel(ref above, index, pixelBytes));
        }
        for (; index < current.Length; index++) {
            current[index] = unchecked((byte)(current[index] +
                Paeth(current[index - pixelBytes], previous[index], previous[index - pixelBytes])));
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<short> RestorePair(Vector128<short> up, Vector128<short> corner, Vector128<short> residual,
        ref Vector64<short> left) {
        Vector128<short> split = corner + corner + corner - up;
        Vector128<short> far = split - up;
        Vector128<short> lowest = Vector128.Min(up, far);
        Vector128<short> highest = Vector128.Max(up, far);
        // Rounded up, and one more when the pixel above is the smaller candidate, because it wins the tie.
        Vector128<short> middle = Vector128.ShiftRightArithmetic(split - Vector128.LessThan(up, corner) + Vector128<short>.One, 1);
        // Both high bytes are zero, so a bytewise sum is the low byte modulo 256.
        Vector128<short> smaller = (Vector128.Min(up, corner).AsByte() + residual.AsByte()).AsInt16();
        Vector128<short> larger = (Vector128.Max(up, corner).AsByte() + residual.AsByte()).AsInt16();
        Vector64<short> first = RestorePixel(left, lowest.GetLower(), highest.GetLower(), middle.GetLower(),
            smaller.GetLower(), larger.GetLower(), residual.GetLower());
        left = RestorePixel(first, lowest.GetUpper(), highest.GetUpper(), middle.GetUpper(),
            smaller.GetUpper(), larger.GetUpper(), residual.GetUpper());
        return Vector128.Create(first, left);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector64<short> RestorePixel(Vector64<short> left, Vector64<short> lowest, Vector64<short> highest,
        Vector64<short> middle, Vector64<short> smaller, Vector64<short> larger, Vector64<short> residual) {
        Vector64<short> between = Vector64.GreaterThan(left, lowest) & Vector64.GreaterThan(highest, left);
        Vector64<short> nearer = Vector64.ConditionalSelect(Vector64.GreaterThan(middle, left), smaller, larger);
        return Vector64.ConditionalSelect(between, nearer, (left.AsByte() + residual.AsByte()).AsInt16());
    }
}
#endif
