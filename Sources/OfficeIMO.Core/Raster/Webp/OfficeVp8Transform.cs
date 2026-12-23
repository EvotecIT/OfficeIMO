// Adapted from CodeGlyphX, commit fc25e2fcf795d9c9a09b88708c47bdfeed5c446d.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation removes diagnostic scaffolding and adds bounded cancellation/resource handling.
#if NET10_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Drawing;

/// <summary>Integer reconstruction transforms shared by VP8 encoding and decoding.</summary>
internal static class OfficeVp8Transform {
    private const int BlockSize = 4;
    private const int CoefficientsPerBlock = 16;
    private const int IdctCospi8Sqrt2Minus1 = 20091;
    private const int IdctSinpi8Sqrt2 = 35468;
    internal static int[] InverseTransform4x4(int[] input) {
        var output = new int[CoefficientsPerBlock];
        var temp = new int[CoefficientsPerBlock];
        InverseTransform4x4(input, temp, output);
        return output;
    }

    internal static void InverseTransform4x4(int[] input, int[] temp, int[] output) {
#if NET10_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            InverseTransformVector(input, output);
            return;
        }
#endif
        for (var i = 0; i < BlockSize; i++) {
            var ip0 = input[i];
            var ip4 = input[i + 4];
            var ip8 = input[i + 8];
            var ip12 = input[i + 12];

            var a1 = ip0 + ip8;
            var b1 = ip0 - ip8;
            var temp1 = (ip4 * IdctSinpi8Sqrt2) >> 16;
            var temp2 = ip12 + ((ip12 * IdctCospi8Sqrt2Minus1) >> 16);
            var c1 = temp1 - temp2;
            temp1 = ip4 + ((ip4 * IdctCospi8Sqrt2Minus1) >> 16);
            temp2 = (ip12 * IdctSinpi8Sqrt2) >> 16;
            var d1 = temp1 + temp2;

            temp[i] = unchecked((short)(a1 + d1));
            temp[i + 12] = unchecked((short)(a1 - d1));
            temp[i + 4] = unchecked((short)(b1 + c1));
            temp[i + 8] = unchecked((short)(b1 - c1));
        }

        for (var i = 0; i < BlockSize; i++) {
            var baseIndex = i * BlockSize;
            var t0 = temp[baseIndex];
            var t1 = temp[baseIndex + 1];
            var t2 = temp[baseIndex + 2];
            var t3 = temp[baseIndex + 3];

            var a1 = t0 + t2;
            var b1 = t0 - t2;
            var temp1 = (t1 * IdctSinpi8Sqrt2) >> 16;
            var temp2 = t3 + ((t3 * IdctCospi8Sqrt2Minus1) >> 16);
            var c1 = temp1 - temp2;
            temp1 = t1 + ((t1 * IdctCospi8Sqrt2Minus1) >> 16);
            temp2 = (t3 * IdctSinpi8Sqrt2) >> 16;
            var d1 = temp1 + temp2;

            output[baseIndex] = unchecked((short)((a1 + d1 + 4) >> 3));
            output[baseIndex + 3] = unchecked((short)((a1 - d1 + 4) >> 3));
            output[baseIndex + 1] = unchecked((short)((b1 + c1 + 4) >> 3));
            output[baseIndex + 2] = unchecked((short)((b1 - c1 + 4) >> 3));
        }

    }

#if NET10_0_OR_GREATER
    private static void InverseTransformVector(ReadOnlySpan<int> input, Span<int> output) {
        Vector128<int> x0 = Vector128.Create(input), x1 = Vector128.Create(input[4..]);
        Vector128<int> x2 = Vector128.Create(input[8..]), x3 = Vector128.Create(input[12..]);
        InversePass(ref x0, ref x1, ref x2, ref x3);
        // Both passes keep 16 bits of every value, as the scalar transform does; transposing in 16 bits applies that.
        Transpose(ref x0, ref x1, ref x2, ref x3);
        x0 += Vector128.Create(4);
        InversePass(ref x0, ref x1, ref x2, ref x3);
        x0 >>= 3;
        x1 >>= 3;
        x2 >>= 3;
        x3 >>= 3;
        Transpose(ref x0, ref x1, ref x2, ref x3);
        x0.CopyTo(output);
        x1.CopyTo(output[4..]);
        x2.CopyTo(output[8..]);
        x3.CopyTo(output[12..]);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void InversePass(ref Vector128<int> x0, ref Vector128<int> x1, ref Vector128<int> x2, ref Vector128<int> x3) {
        Vector128<int> sum = x0 + x2, difference = x0 - x2;
        Vector128<int> c = ((x1 * IdctSinpi8Sqrt2) >> 16) - (x3 + ((x3 * IdctCospi8Sqrt2Minus1) >> 16));
        Vector128<int> d = x1 + ((x1 * IdctCospi8Sqrt2Minus1) >> 16) + ((x3 * IdctSinpi8Sqrt2) >> 16);
        x0 = sum + d;
        x1 = difference + c;
        x2 = difference - c;
        x3 = sum - d;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Transpose(ref Vector128<int> x0, ref Vector128<int> x1, ref Vector128<int> x2, ref Vector128<int> x3) {
        Vector128<short> interleave = Vector128.Create((short)0, 4, 1, 5, 2, 6, 3, 7);
        Vector128<int> upper = Vector128.Shuffle(Vector128.Narrow(x0, x1), interleave).AsInt32();
        Vector128<int> lower = Vector128.Shuffle(Vector128.Narrow(x2, x3), interleave).AsInt32();
        Vector128<int> pairs = Vector128.Create(0, 2, 1, 3);
        Vector128<short> left = Vector128.Shuffle(Vector128.Create(upper.GetLower(), lower.GetLower()), pairs).AsInt16();
        Vector128<short> right = Vector128.Shuffle(Vector128.Create(upper.GetUpper(), lower.GetUpper()), pairs).AsInt16();
        x0 = Vector128.WidenLower(left);
        x1 = Vector128.WidenUpper(left);
        x2 = Vector128.WidenLower(right);
        x3 = Vector128.WidenUpper(right);
    }
#endif

    internal static int[] InverseWalshTransform4x4(int[] input) {
        var temp = new int[CoefficientsPerBlock];
        var output = new int[CoefficientsPerBlock];
        InverseWalshTransform4x4(input, temp, output);
        return output;
    }

    internal static void InverseWalshTransform4x4(int[] input, int[] temp, int[] output) {

        for (var i = 0; i < BlockSize; i++) {
            var ip0 = input[i];
            var ip4 = input[i + 4];
            var ip8 = input[i + 8];
            var ip12 = input[i + 12];

            var a1 = ip0 + ip12;
            var b1 = ip4 + ip8;
            var c1 = ip4 - ip8;
            var d1 = ip0 - ip12;

            temp[i] = unchecked((short)(a1 + b1));
            temp[i + 4] = unchecked((short)(c1 + d1));
            temp[i + 8] = unchecked((short)(a1 - b1));
            temp[i + 12] = unchecked((short)(d1 - c1));
        }

        for (var i = 0; i < BlockSize; i++) {
            var baseIndex = i * BlockSize;
            var t0 = temp[baseIndex];
            var t1 = temp[baseIndex + 1];
            var t2 = temp[baseIndex + 2];
            var t3 = temp[baseIndex + 3];

            var a1 = t0 + t3;
            var b1 = t1 + t2;
            var c1 = t1 - t2;
            var d1 = t0 - t3;

            var a2 = a1 + b1;
            var b2 = c1 + d1;
            var c2 = a1 - b1;
            var d2 = d1 - c1;

            output[baseIndex] = unchecked((short)((a2 + 3) >> 3));
            output[baseIndex + 1] = unchecked((short)((b2 + 3) >> 3));
            output[baseIndex + 2] = unchecked((short)((c2 + 3) >> 3));
            output[baseIndex + 3] = unchecked((short)((d2 + 3) >> 3));
        }

    }
}
