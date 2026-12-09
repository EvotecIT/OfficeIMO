#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
using System.Runtime.Intrinsics.X86;
#endif

namespace OfficeIMO.Core.Internal;

/// <summary>Adler-32 from RFC 1950: two sums modulo 65521, packed as <c>(b &lt;&lt; 16) | a</c>.</summary>
/// <remarks>The packed value is the running state: start from <see cref="Begin"/>; the state after the last byte is the
/// checksum, with no final step.</remarks>
internal static class OfficeAdler32 {
    private const uint Modulus = 65521;
    // The largest run of bytes whose unreduced sums still fit in uint when every byte is FF and the state is near the
    // modulus.
    private const int BlockLength = 5552;

    internal static uint Begin() => 1;

    internal static uint Append(uint adler, byte[] data, int offset, int count) {
        ArgumentNullException.ThrowIfNull(data);
        if (offset < 0 || count < 0 || offset > data.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
        uint a = adler & 0xFFFF, b = adler >> 16;
        if (a >= Modulus || b >= Modulus) throw new ArgumentException("The Adler-32 state is not a valid checksum.", nameof(adler));
        while (count > 0) {
            int block = Math.Min(BlockLength, count);
            AppendBlock(data, offset, block, ref a, ref b);
            offset += block;
            count -= block;
        }
        return (b << 16) | a;
    }

#if NET8_0_OR_GREATER
    internal static uint Append(uint adler, ReadOnlySpan<byte> data) {
        uint a = adler & 0xFFFF, b = adler >> 16;
        if (a >= Modulus || b >= Modulus) throw new ArgumentException("The Adler-32 state is not a valid checksum.", nameof(adler));
        while (!data.IsEmpty) {
            int count = Math.Min(BlockLength, data.Length);
            AppendBlock(data.Slice(0, count), ref a, ref b);
            data = data.Slice(count);
        }
        return (b << 16) | a;
    }

    private static void AppendBlock(byte[] data, int offset, int count, ref uint a, ref uint b) =>
        AppendBlock(new ReadOnlySpan<byte>(data, offset, count), ref a, ref b);
#endif

    /// <summary>Advances the state by one byte.</summary>
    internal static uint AppendByte(uint adler, byte value) {
        uint a = ((adler & 0xFFFF) + value) % Modulus;
        uint b = ((adler >> 16) + a) % Modulus;
        return (b << 16) | a;
    }

#if NET8_0_OR_GREATER
    private static void AppendBlock(ReadOnlySpan<byte> data, ref uint a, ref uint b) {
        int offset = 0, end = data.Length;
        ref byte first = ref MemoryMarshal.GetReference(data);
        if (Avx2.IsSupported && end >= 32) {
            Vector256<sbyte> weights = Vector256.Create((sbyte)32, 31, 30, 29, 28, 27, 26, 25,
                24, 23, 22, 21, 20, 19, 18, 17, 16, 15, 14, 13, 12, 11, 10, 9,
                8, 7, 6, 5, 4, 3, 2, 1);
            Vector256<short> ones = Vector256.Create((short)1);
            for (; offset <= end - 32; offset += 32) {
                Vector256<byte> bytes = Vector256.LoadUnsafe(ref first, (nuint)offset);
                uint sum = (uint)Vector256.Sum(Avx2.SumAbsoluteDifferences(bytes, Vector256<byte>.Zero).AsUInt64());
                // Positive weights give adjacent pair sums <= 16065, so the
                // signed, saturating first multiply/add cannot lose information.
                uint weighted = (uint)Vector256.Sum(Avx2.MultiplyAddAdjacent(
                    Avx2.MultiplyAddAdjacent(bytes, weights), ones));
                b += 32U * a + weighted;
                a += sum;
            }
        }
        if (Vector128.IsHardwareAccelerated && end - offset >= 16) {
            // Sixteen bytes per step: a gains their sum and b gains 16a plus the bytes weighted 16 down to 1,
            // the same exact integer totals as the byte loop.
            Vector128<ushort> weightsLow = Vector128.Create((ushort)16, 15, 14, 13, 12, 11, 10, 9);
            Vector128<ushort> weightsHigh = Vector128.Create((ushort)8, 7, 6, 5, 4, 3, 2, 1);
            for (; offset <= end - 16; offset += 16) {
                Vector128<byte> bytes = Vector128.LoadUnsafe(ref first, (nuint)offset);
                (Vector128<ushort> low, Vector128<ushort> high) = Vector128.Widen(bytes);
                (Vector128<uint> sumLow, Vector128<uint> sumHigh) = Vector128.Widen(low + high);
                (Vector128<uint> weightedLow, Vector128<uint> weightedHigh) = Vector128.Widen(low * weightsLow + high * weightsHigh);
                b += 16U * a + Vector128.Sum(weightedLow + weightedHigh);
                a += Vector128.Sum(sumLow + sumHigh);
            }
        }
#else
    private static void AppendBlock(byte[] data, int offset, int count, ref uint a, ref uint b) {
        int end = offset + count;
#endif
        while (offset < end) {
            a += data[offset++];
            b += a;
        }
        a %= Modulus;
        b %= Modulus;
    }
}
