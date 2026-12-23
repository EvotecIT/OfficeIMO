// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

#if NET10_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    private const int ChromaRounding = 1 << 17;

    /// <summary>
    /// Converts the image to 4:2:0 planes padded to whole macroblocks. The padding repeats the last column and row.
    /// </summary>
    private void ConvertRgbaToYuv420(byte[] rgba, int width, int height, int stride, bool hasAlpha, int paddedWidth, int paddedHeight,
        out byte[] yPlane, out byte[] uPlane, out byte[] vPlane) {
        int chromaWidth = (width + 1) >> 1, chromaHeight = (height + 1) >> 1;
        int paddedChromaWidth = paddedWidth / 2, paddedChromaHeight = paddedHeight / 2;
        yPlane = new byte[checked(paddedWidth * paddedHeight)];
        uPlane = new byte[checked(paddedChromaWidth * paddedChromaHeight)];
        vPlane = new byte[uPlane.Length];

        for (int y = 0; y < height; y++) {
            if ((y & 15) == 0) Checkpoint();
            int at = y * stride, to = y * paddedWidth;
            int x = 0;
#if NET10_0_OR_GREATER
            if (Vector128.IsHardwareAccelerated && width >= 16) {
                x = ConvertLumaVector(rgba.AsSpan(at, width * 4), yPlane.AsSpan(to, width));
                at += x * 4;
            }
#endif
            for (; x < width; x++, at += 4) {
                yPlane[to + x] = ClampToByte(16 + ((16839 * rgba[at] + 33059 * rgba[at + 1] + 6420 * rgba[at + 2] + 32768) >> 16));
            }
        }
        for (int y = 0; y < chromaHeight; y++) {
            if ((y & 15) == 0) Checkpoint();
            int upper = 2 * y * stride, to = y * paddedChromaWidth;
            // An odd last row or column averages the pixels it has; counting them twice gives the same average.
            int lower = 2 * y + 1 < height ? upper + stride : upper;
            int x = 0;
#if NET10_0_OR_GREATER
            if (Vector128.IsHardwareAccelerated && !hasAlpha && width >= 16) {
                x = ConvertChromaVector(rgba.AsSpan(upper, width * 4), rgba.AsSpan(lower, width * 4),
                    uPlane.AsSpan(to, chromaWidth), vPlane.AsSpan(to, chromaWidth));
            }
#endif
            for (; x < chromaWidth; x++) {
                int left = 8 * x, right = 2 * x + 1 < width ? left + 4 : left;
                int first = upper + left, second = upper + right, third = lower + left, fourth = lower + right;
                if (hasAlpha) {
                    // Transparent pixels take the color of a visible one, so that it does not fade at the edge.
                    int visible = rgba[first + 3] != 0 ? first : rgba[second + 3] != 0 ? second : rgba[third + 3] != 0 ? third : fourth;
                    if (rgba[second + 3] == 0) second = visible;
                    if (rgba[third + 3] == 0) third = visible;
                    if (rgba[fourth + 3] == 0) fourth = visible;
                    first = visible;
                }
                int red = rgba[first] + rgba[second] + rgba[third] + rgba[fourth];
                int green = rgba[first + 1] + rgba[second + 1] + rgba[third + 1] + rgba[fourth + 1];
                int blue = rgba[first + 2] + rgba[second + 2] + rgba[third + 2] + rgba[fourth + 2];
                uPlane[to + x] = ClampToByte(128 + ((-9719 * red - 19081 * green + 28800 * blue + ChromaRounding) >> 18));
                vPlane[to + x] = ClampToByte(128 + ((28800 * red - 24116 * green - 4684 * blue + ChromaRounding) >> 18));
            }
        }
        if (hasAlpha) HideTransparentPixels(rgba, width, height, stride, paddedWidth, yPlane, uPlane, vPlane);
        PadPlane(yPlane, width, height, paddedWidth, paddedHeight);
        PadPlane(uPlane, chromaWidth, chromaHeight, paddedChromaWidth, paddedChromaHeight);
        PadPlane(vPlane, chromaWidth, chromaHeight, paddedChromaWidth, paddedChromaHeight);
    }

#if NET10_0_OR_GREATER
    /// <summary>Converts whole groups of 16 pixels and returns how many pixels that was.</summary>
    private static int ConvertLumaVector(ReadOnlySpan<byte> rgba, Span<byte> luma) {
        ref uint pixels = ref Unsafe.As<byte, uint>(ref MemoryMarshal.GetReference(rgba));
        ref byte output = ref MemoryMarshal.GetReference(luma);
        int x = 0;
        for (; x <= luma.Length - 16; x += 16) {
            Vector128<ushort> lower = Vector128.Narrow(Luma(Vector128.LoadUnsafe(ref pixels, (nuint)x)), Luma(Vector128.LoadUnsafe(ref pixels, (nuint)x + 4)));
            Vector128<ushort> upper = Vector128.Narrow(Luma(Vector128.LoadUnsafe(ref pixels, (nuint)x + 8)), Luma(Vector128.LoadUnsafe(ref pixels, (nuint)x + 12)));
            Vector128.Narrow(lower, upper).StoreUnsafe(ref output, (nuint)x);
        }
        return x;
    }

    // The weights add up to less than 220, so the result always fits a byte.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<uint> Luma(Vector128<uint> pixels) {
        Vector128<uint> channel = Vector128.Create(255U);
        return ((pixels & channel) * 16839U + ((pixels >>> 8) & channel) * 33059U + ((pixels >>> 16) & channel) * 6420U +
            Vector128.Create(32768U + (16U << 16))) >>> 16;
    }

    /// <summary>Converts whole groups of 16 pixels of two rows and returns how many chroma samples that made.</summary>
    private static int ConvertChromaVector(ReadOnlySpan<byte> upper, ReadOnlySpan<byte> lower, Span<byte> u, Span<byte> v) {
        ref uint first = ref Unsafe.As<byte, uint>(ref MemoryMarshal.GetReference(upper));
        ref uint second = ref Unsafe.As<byte, uint>(ref MemoryMarshal.GetReference(lower));
        int x = 0;
        for (; x <= upper.Length / 8 - 8; x += 8) {
            Chroma(ref first, ref second, (nuint)x * 2, out Vector128<int> u0, out Vector128<int> v0);
            Chroma(ref first, ref second, (nuint)x * 2 + 8, out Vector128<int> u1, out Vector128<int> v1);
            Vector128<short> narrowU = Vector128.Narrow(u0, u1), narrowV = Vector128.Narrow(v0, v1);
            Vector128.Narrow(narrowU, narrowV).AsUInt64().GetLower().CopyTo(MemoryMarshal.Cast<byte, ulong>(u.Slice(x, 8)));
            Vector128.Narrow(narrowU, narrowV).AsUInt64().GetUpper().CopyTo(MemoryMarshal.Cast<byte, ulong>(v.Slice(x, 8)));
        }
        return x;
    }

    /// <summary>Averages 8 pixels of two rows into four samples of each chroma plane.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Chroma(ref uint first, ref uint second, nuint at, out Vector128<int> u, out Vector128<int> v) {
        Vector128<uint> channel = Vector128.Create(255U);
        Vector128<uint> a = Vector128.LoadUnsafe(ref first, at), b = Vector128.LoadUnsafe(ref first, at + 4);
        Vector128<uint> c = Vector128.LoadUnsafe(ref second, at), d = Vector128.LoadUnsafe(ref second, at + 4);
        Vector128<int> red = AddPairs((a & channel) + (c & channel), (b & channel) + (d & channel));
        Vector128<int> green = AddPairs(((a >>> 8) & channel) + ((c >>> 8) & channel), ((b >>> 8) & channel) + ((d >>> 8) & channel));
        Vector128<int> blue = AddPairs(((a >>> 16) & channel) + ((c >>> 16) & channel), ((b >>> 16) & channel) + ((d >>> 16) & channel));
        Vector128<int> offset = Vector128.Create(ChromaRounding + (128 << 18));
        // The weights of each plane add up to zero and stay within 112 of the middle, so the results fit a byte.
        u = (red * -9719 + green * -19081 + blue * 28800 + offset) >> 18;
        v = (red * 28800 + green * -24116 + blue * -4684 + offset) >> 18;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<int> AddPairs(Vector128<uint> lower, Vector128<uint> upper) =>
        Vector128.Narrow(lower.AsUInt64() + (lower.AsUInt64() >>> 32), upper.AsUInt64() + (upper.AsUInt64() >>> 32)).AsInt32();
#endif

    /// <summary>
    /// Replaces the colors of fully transparent pixels, which are never seen, with the average of the visible pixels
    /// around them. The edges of a transparent area then cost nothing, and the area itself continues its neighbour.
    /// </summary>
    private void HideTransparentPixels(byte[] rgba, int width, int height, int stride, int paddedWidth,
        byte[] yPlane, byte[] uPlane, byte[] vPlane) {
        const int size = 8;
        for (int top = 0; top < height; top += size) {
            Checkpoint();
            int bottom = Math.Min(height, top + size);
            byte luma = 128, chromaU = 128, chromaV = 128;
            for (int left = 0; left < width; left += size) {
                int right = Math.Min(width, left + size);
                int visible = 0, sum = 0, sumU = 0, sumV = 0;
                for (int y = top; y < bottom; y++) {
                    for (int x = left; x < right; x++) {
                        if (rgba[y * stride + x * 4 + 3] == 0) continue;
                        int chroma = (y >> 1) * (paddedWidth / 2) + (x >> 1);
                        visible++;
                        sum += yPlane[y * paddedWidth + x];
                        sumU += uPlane[chroma];
                        sumV += vPlane[chroma];
                    }
                }
                if (visible == (bottom - top) * (right - left)) continue;
                if (visible > 0) {
                    luma = (byte)((sum + visible / 2) / visible);
                    chromaU = (byte)((sumU + visible / 2) / visible);
                    chromaV = (byte)((sumV + visible / 2) / visible);
                }
                for (int y = top; y < bottom; y++) {
                    for (int x = left; x < right; x++) {
                        if (rgba[y * stride + x * 4 + 3] == 0) yPlane[y * paddedWidth + x] = luma;
                    }
                }
                for (int y = top; y < bottom; y += 2) {
                    for (int x = left; x < right; x += 2) {
                        if (CountVisible(rgba, width, height, stride, x, y) > 0) continue;
                        int chroma = (y >> 1) * (paddedWidth / 2) + (x >> 1);
                        uPlane[chroma] = chromaU;
                        vPlane[chroma] = chromaV;
                    }
                }
            }
        }
    }

    private static int CountVisible(byte[] rgba, int width, int height, int stride, int x, int y) {
        int visible = 0;
        for (int row = y; row < Math.Min(height, y + 2); row++) {
            for (int column = x; column < Math.Min(width, x + 2); column++) {
                if (rgba[row * stride + column * 4 + 3] != 0) visible++;
            }
        }
        return visible;
    }

    private void PadPlane(byte[] plane, int width, int height, int paddedWidth, int paddedHeight) {
        if (width != paddedWidth) {
            for (int y = 0; y < height; y++) {
                byte last = plane[y * paddedWidth + width - 1];
                for (int x = width; x < paddedWidth; x++) plane[y * paddedWidth + x] = last;
            }
        }
        for (int y = height; y < paddedHeight; y++) {
            Checkpoint();
            Buffer.BlockCopy(plane, (height - 1) * paddedWidth, plane, y * paddedWidth, paddedWidth);
        }
    }
}
