#if NET10_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Drawing;

/// <summary>Sums of absolute differences between a source block and each way of predicting it.</summary>
internal static partial class OfficeVp8Prediction {
    internal const int BlockModeCount = 4;
    private const int SubblockModeCount = 10;

    /// <summary>
    /// Adds the cost of the DC, vertical, horizontal and TM modes of a 16x16 or 8x8 block to <paramref name="costs"/>.
    /// The edges must be loaded, and the block must lie inside the source plane.
    /// </summary>
    internal static void AddBlockCosts(byte[] source, int position, int stride, int size, OfficeVp8DecodeScratch scratch,
        int dc, int corner, int[] costs) {
        byte[] top = scratch.BlockTop, left = scratch.BlockLeft;
#if NET10_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            AddBlockCostsVector(source.AsSpan(position, (size - 1) * stride + size), stride, size, top, left, dc, corner, costs);
            return;
        }
#endif
        int flat = 0, vertical = 0, horizontal = 0, gradient = 0;
        for (int row = 0; row < size; row++) {
            int at = position + row * stride, side = left[row], offset = side - corner;
            for (int col = 0; col < size; col++) {
                int sample = source[at + col], above = top[col];
                flat += Math.Abs(sample - dc);
                vertical += Math.Abs(sample - above);
                horizontal += Math.Abs(sample - side);
                gradient += Math.Abs(sample - ClampToByte(above + offset));
            }
        }
        costs[0] += flat;
        costs[ModeVPred] += vertical;
        costs[ModeHPred] += horizontal;
        costs[ModeTMPred] += gradient;
    }

    /// <summary>
    /// Finds the 4x4 mode closest to the source; the first listed wins a tie. The edge must be loaded in the
    /// scratch, and the block must lie inside the source plane.
    /// </summary>
    internal static int ChooseSubblockMode(byte[] source, int position, int stride, OfficeVp8DecodeScratch scratch, out int bestCost) {
        byte[] edge = scratch.SubblockEdge;
#if NET10_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            return ChooseSubblockModeVector(source.AsSpan(position, 3 * stride + 4), stride, edge, out bestCost);
        }
#endif
        byte[] predicted = scratch.Predicted;
        int bestMode = 0;
        bestCost = int.MaxValue;
        for (int mode = 0; mode < SubblockModeCount; mode++) {
            PredictSubblock(edge, mode, predicted, scratch.FilteredEdge);
            int cost = 0;
            for (int row = 0; row < 4; row++) {
                int at = position + row * stride;
                for (int col = 0; col < 4; col++) cost += Math.Abs(source[at + col] - predicted[row * 4 + col]);
            }
            if (cost < bestCost) {
                bestCost = cost;
                bestMode = mode;
            }
        }
        return bestMode;
    }

#if NET10_0_OR_GREATER
    private static void AddBlockCostsVector(ReadOnlySpan<byte> source, int stride, int size, byte[] top, byte[] left,
        int dc, int corner, int[] costs) {
        // An 8-pixel row leaves the upper half of every vector equal, so it adds nothing to a cost.
        Vector128<byte> above = LoadRow(top, size);
        Vector128<byte> mask = size == 16 ? Vector128<byte>.AllBitsSet : Vector128.Create(ulong.MaxValue, 0UL).AsByte();
        Vector128<byte> average = Vector128.Create((byte)dc) & mask;
        Vector128<ushort> flat = default, vertical = default, horizontal = default, gradient = default;
        for (int row = 0; row < size; row++) {
            Vector128<byte> sample = LoadRow(source.Slice(row * stride, size), size);
            Vector128<byte> side = Vector128.Create(left[row]) & mask;
            int offset = left[row] - corner;
            Vector128<byte> shifted = offset >= 0
                ? Vector128.AddSaturate(above, Vector128.Create((byte)offset)) & mask
                : Vector128.SubtractSaturate(above, Vector128.Create((byte)-offset));
            // At most 16 rows of two differences each: a lane cannot pass 8160.
            flat += PairDifferences(sample, average);
            vertical += PairDifferences(sample, above);
            horizontal += PairDifferences(sample, side);
            gradient += PairDifferences(sample, shifted);
        }
        costs[0] += SumLanes(flat);
        costs[ModeVPred] += SumLanes(vertical);
        costs[ModeHPred] += SumLanes(horizontal);
        costs[ModeTMPred] += SumLanes(gradient);
    }

    private static int ChooseSubblockModeVector(ReadOnlySpan<byte> source, int stride, byte[] edge, out int bestCost) {
        Vector128<byte> sample = Vector128.Create(
            MemoryMarshal.Read<uint>(source),
            MemoryMarshal.Read<uint>(source[stride..]),
            MemoryMarshal.Read<uint>(source[(2 * stride)..]),
            MemoryMarshal.Read<uint>(source[(3 * stride)..])).AsByte();
        // The edge repeats its outermost pixel at both ends.
        Vector128<byte> raw = Vector128.Create(edge);
        Vector128<byte> current = Vector128.Shuffle(raw, Vector128.Create((byte)0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 12, 12, 12));
        Vector128<byte> previous = Vector128.Shuffle(raw, Vector128.Create((byte)0, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 12, 12));
        Vector128<byte> next = Vector128.Shuffle(raw, Vector128.Create((byte)1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 12, 12, 12, 12));
        // Three-tap averages centred on each edge pixel, and two-tap averages of each pixel and the next.
        Vector128<byte> three = Vector128.Narrow(
            Average3(Vector128.WidenLower(previous), Vector128.WidenLower(current), Vector128.WidenLower(next)),
            Average3(Vector128.WidenUpper(previous), Vector128.WidenUpper(current), Vector128.WidenUpper(next)));
        Vector128<byte> two = (current | next) - ((current ^ next) >>> 1);

        bestCost = Cost(sample, Vector128.Create(SubblockDc(edge)));
        int bestMode = 0;
        int corner = edge[EdgeCorner];
        Vector128<short> topRow = Vector128.Create(edge[5], edge[6], edge[7], edge[8], edge[5], edge[6], edge[7], (short)edge[8]);
        Vector128<short> upper = topRow + Vector128.Create(Vector64.Create((short)(edge[3] - corner)), Vector64.Create((short)(edge[2] - corner)));
        Vector128<short> lower = topRow + Vector128.Create(Vector64.Create((short)(edge[1] - corner)), Vector64.Create((short)(edge[0] - corner)));
        Consider(BModeTMPred, Vector128.Narrow(Clamp(upper), Clamp(lower)), sample, ref bestCost, ref bestMode);
        Consider(BModeVEPred, Vector128.Shuffle(three, Vector128.Create((byte)5, 6, 7, 8, 5, 6, 7, 8, 5, 6, 7, 8, 5, 6, 7, 8)),
            sample, ref bestCost, ref bestMode);
        Consider(BModeHEPred, Vector128.Shuffle(three, Vector128.Create((byte)3, 3, 3, 3, 2, 2, 2, 2, 1, 1, 1, 1, 0, 0, 0, 0)),
            sample, ref bestCost, ref bestMode);
        Consider(BModeLDPred, Vector128.Shuffle(three, Vector128.Create((byte)6, 7, 8, 9, 7, 8, 9, 10, 8, 9, 10, 11, 9, 10, 11, 12)),
            sample, ref bestCost, ref bestMode);
        Consider(BModeRDPred, Vector128.Shuffle(three, Vector128.Create((byte)4, 5, 6, 7, 3, 4, 5, 6, 2, 3, 4, 5, 1, 2, 3, 4)),
            sample, ref bestCost, ref bestMode);
        // The other modes mix both averages; an index past the vector reads zero.
        Consider(BModeVRPred,
            Vector128.Shuffle(three, Vector128.Create((byte)255, 255, 255, 255, 4, 5, 6, 7, 3, 255, 255, 255, 2, 4, 5, 6)) |
            Vector128.Shuffle(two, Vector128.Create((byte)4, 5, 6, 7, 255, 255, 255, 255, 255, 4, 5, 6, 255, 255, 255, 255)),
            sample, ref bestCost, ref bestMode);
        Consider(BModeVLPred,
            Vector128.Shuffle(three, Vector128.Create((byte)255, 255, 255, 255, 6, 7, 8, 9, 255, 255, 255, 10, 7, 8, 9, 11)) |
            Vector128.Shuffle(two, Vector128.Create((byte)5, 6, 7, 8, 255, 255, 255, 255, 6, 7, 8, 255, 255, 255, 255, 255)),
            sample, ref bestCost, ref bestMode);
        Consider(BModeHDPred,
            Vector128.Shuffle(three, Vector128.Create((byte)255, 4, 5, 6, 255, 3, 255, 4, 255, 2, 255, 3, 255, 1, 255, 2)) |
            Vector128.Shuffle(two, Vector128.Create((byte)3, 255, 255, 255, 2, 255, 3, 255, 1, 255, 2, 255, 0, 255, 1, 255)),
            sample, ref bestCost, ref bestMode);
        // The pixels past the lowest left one repeat it, which its two-tap position 12 cannot give, so it comes from the edge.
        Consider(BModeHUPred,
            Vector128.Shuffle(three, Vector128.Create((byte)255, 2, 255, 1, 255, 1, 255, 0, 255, 0, 255, 255, 255, 255, 255, 255)) |
            Vector128.Shuffle(two, Vector128.Create((byte)2, 255, 1, 255, 1, 255, 0, 255, 0, 255, 255, 255, 255, 255, 255, 255)) |
            Vector128.Shuffle(raw, Vector128.Create((byte)255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 0, 0, 0, 0, 0, 0)),
            sample, ref bestCost, ref bestMode);
        return bestMode;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void Consider(int mode, Vector128<byte> predicted, Vector128<byte> sample, ref int bestCost, ref int bestMode) {
        int cost = Cost(sample, predicted);
        if (cost < bestCost) {
            bestCost = cost;
            bestMode = mode;
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int Cost(Vector128<byte> first, Vector128<byte> second) => SumLanes(PairDifferences(first, second));

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<ushort> PairDifferences(Vector128<byte> first, Vector128<byte> second) {
        Vector128<ushort> difference = (Vector128.Max(first, second) - Vector128.Min(first, second)).AsUInt16();
        return (difference & Vector128.Create((ushort)255)) + (difference >>> 8);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int SumLanes(Vector128<ushort> lanes) =>
        (int)Vector128.Sum((lanes.AsUInt32() & Vector128.Create(0xFFFFU)) + (lanes.AsUInt32() >>> 16));

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<ushort> Average3(Vector128<ushort> previous, Vector128<ushort> current, Vector128<ushort> next) =>
        (previous + current + current + next + Vector128.Create((ushort)2)) >>> 2;

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<ushort> Clamp(Vector128<short> value) =>
        Vector128.Min(Vector128.Max(value, Vector128<short>.Zero), Vector128.Create((short)255)).AsUInt16();

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> LoadRow(ReadOnlySpan<byte> row, int size) => size == 16
        ? Vector128.Create(row)
        : Vector128.CreateScalar(MemoryMarshal.Read<ulong>(row)).AsByte();
#endif
}
