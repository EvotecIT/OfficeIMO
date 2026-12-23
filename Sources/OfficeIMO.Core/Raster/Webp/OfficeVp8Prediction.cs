// Adapted from CodeGlyphX, commit fc25e2fcf795d9c9a09b88708c47bdfeed5c446d.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation removes diagnostic scaffolding and adds bounded cancellation/resource handling.

namespace OfficeIMO.Drawing;

/// <summary>VP8 intra prediction shared by encoding and decoding.</summary>
internal static partial class OfficeVp8Prediction {
    private const int ModeVPred = 1, ModeHPred = 2, ModeTMPred = 3;
    private const int BModeTMPred = 1, BModeVEPred = 2, BModeHEPred = 3, BModeLDPred = 4,
        BModeRDPred = 5, BModeVRPred = 6, BModeVLPred = 7, BModeHDPred = 8, BModeHUPred = 9;
    // The edge of a 4x4 block runs from its lowest left neighbour up to the corner and on to the eighth pixel above.
    private const int EdgeCorner = 4, EdgeTop = 5, EdgeLength = 13;
    // The filtered edge: three-tap averages centred on each edge pixel, the lowest left pixel itself,
    // then two-tap averages of each edge pixel and the next.
    private const int LowestLeft = 13, Average2At = 16;

    // Every mode except DC and TM copies filtered edge pixels, 16 positions for each mode from VE on.
    private static readonly byte[] SubblockPositions = {
        5, 6, 7, 8, 5, 6, 7, 8, 5, 6, 7, 8, 5, 6, 7, 8,
        3, 3, 3, 3, 2, 2, 2, 2, 1, 1, 1, 1, 0, 0, 0, 0,
        6, 7, 8, 9, 7, 8, 9, 10, 8, 9, 10, 11, 9, 10, 11, 12,
        4, 5, 6, 7, 3, 4, 5, 6, 2, 3, 4, 5, 1, 2, 3, 4,
        20, 21, 22, 23, 4, 5, 6, 7, 3, 20, 21, 22, 2, 4, 5, 6,
        21, 22, 23, 24, 6, 7, 8, 9, 22, 23, 24, 10, 7, 8, 9, 11,
        19, 4, 5, 6, 18, 3, 19, 4, 17, 2, 18, 3, 16, 1, 17, 2,
        18, 2, 17, 1, 17, 1, 16, 0, 16, 0, 13, 13, 13, 13, 13, 13
    };

    /// <summary>The 4x4 mode that neighbouring blocks see for a block predicted with its whole macroblock (RFC 6386 section 11.3).</summary>
    internal static byte GetEquivalentSubblockMode(int macroblockMode) => macroblockMode switch {
        ModeVPred => BModeVEPred,
        ModeHPred => BModeHEPred,
        ModeTMPred => BModeTMPred,
        _ => 0
    };

    private static byte ClampToByte(int value) => (byte)Math.Max(0, Math.Min(255, value));
    private static byte GetPlaneSampleOrDefault(byte[] plane, int width, int height, int x, int y, byte fallback) =>
        (uint)x < (uint)width && (uint)y < (uint)height ? plane[y * width + x] : fallback;

    internal static void PredictBlock(byte[] plane, int width, int height, int x, int y, int size, int mode, byte[] predicted, OfficeVp8DecodeScratch scratch) {
        LoadBlockEdges(plane, width, height, x, y, size, scratch, out int dc, out int corner);
        PredictBlock(scratch.BlockTop, scratch.BlockLeft, dc, corner, size, mode, predicted);
    }

    /// <summary>Reads the pixels above and to the left of a 16x16 or 8x8 block, which every mode predicts from.</summary>
    internal static void LoadBlockEdges(byte[] plane, int width, int height, int x, int y, int size,
        OfficeVp8DecodeScratch scratch, out int dc, out int corner) {
        byte[] top = scratch.BlockTop, left = scratch.BlockLeft;
        int sum = 0, count = 0;
        if (y > 0 && x + size <= width) {
            Buffer.BlockCopy(plane, (y - 1) * width + x, top, 0, size);
        } else {
            for (int i = 0; i < size; i++) {
                top[i] = GetPlaneSampleOrDefault(plane, width, height, Math.Min(width - 1, x + i), y - 1, 127);
            }
        }
        for (int i = 0; i < size; i++) {
            left[i] = GetPlaneSampleOrDefault(plane, width, height, x - 1, Math.Min(height - 1, y + i), 129);
        }
        if (y > 0) {
            for (int i = 0; i < size; i++) sum += top[i];
            count += size;
        }
        if (x > 0) {
            for (int i = 0; i < size; i++) sum += left[i];
            count += size;
        }
        dc = count == 0 ? 128 : (sum + count / 2) / count;
        corner = GetPlaneSampleOrDefault(plane, width, height, x - 1, y - 1, y == 0 ? (byte)127 : (byte)129);
    }

    /// <summary>Predicts a 16x16 or 8x8 block from edges that are already loaded.</summary>
    internal static void PredictBlock(byte[] top, byte[] left, int dc, int corner, int size, int mode, byte[] predicted) {
        for (int row = 0; row < size; row++) {
            int at = row * size;
            if (mode == ModeVPred) {
                Buffer.BlockCopy(top, 0, predicted, at, size);
            } else if (mode == ModeTMPred) {
                int offset = left[row] - corner;
                for (int col = 0; col < size; col++) predicted[at + col] = ClampToByte(top[col] + offset);
            } else {
                byte value = mode == ModeHPred ? left[row] : (byte)dc;
                for (int col = 0; col < size; col++) predicted[at + col] = value;
            }
        }
    }

    internal static void PredictSubblock(byte[] plane, int width, int height, int x, int y, int mode, byte[] predicted, OfficeVp8DecodeScratch scratch) {
        byte[] edge = scratch.SubblockEdge;
        LoadSubblockEdge(plane, width, height, x, y, edge);
        PredictSubblock(edge, mode, predicted, scratch.FilteredEdge);
    }

    /// <summary>Reads the 13 pixels around a 4x4 block that its modes predict from.</summary>
    internal static void LoadSubblockEdge(byte[] plane, int width, int height, int x, int y, byte[] edge) {
        // The blocks of a macroblock's last column take their upper right pixels from the row above the macroblock.
        int rightRow = x % 16 == 12 ? y / 16 * 16 - 1 : y - 1;
        if (x > 0 && y > 0 && rightRow >= 0 && x + 8 <= width && y + 4 <= height) {
            int above = (y - 1) * width + x;
            edge[EdgeCorner] = plane[above - 1];
            int left = above + width - 1;
            edge[3] = plane[left];
            edge[2] = plane[left + width];
            edge[1] = plane[left + 2 * width];
            edge[0] = plane[left + 3 * width];
            int right = rightRow * width + x;
            for (int i = 0; i < 4; i++) {
                edge[EdgeTop + i] = plane[above + i];
                edge[EdgeTop + 4 + i] = plane[right + 4 + i];
            }
            return;
        }
        edge[EdgeCorner] = GetPlaneSampleOrDefault(plane, width, height, x - 1, y - 1, y == 0 ? (byte)127 : (byte)129);
        for (int i = 0; i < 4; i++) {
            edge[3 - i] = GetPlaneSampleOrDefault(plane, width, height, x - 1, Math.Min(height - 1, y + i), 129);
        }
        for (int i = 0; i < 8; i++) {
            edge[EdgeTop + i] = GetPlaneSampleOrDefault(plane, width, height, Math.Min(width - 1, x + i),
                i >= 4 ? rightRow : y - 1, 127);
        }
    }

    /// <summary>Predicts a 4x4 block from an edge that is already loaded.</summary>
    internal static void PredictSubblock(byte[] edge, int mode, byte[] predicted, byte[] filtered) {
        if (mode == BModeTMPred) {
            for (int row = 0; row < 4; row++) {
                int offset = edge[3 - row] - edge[EdgeCorner];
                for (int col = 0; col < 4; col++) predicted[row * 4 + col] = ClampToByte(edge[EdgeTop + col] + offset);
            }
            return;
        }
        if (mode < BModeVEPred || mode > BModeHUPred) {
            byte dc = SubblockDc(edge);
            for (int index = 0; index < 16; index++) predicted[index] = dc;
            return;
        }
        FilterSubblockEdge(edge, filtered);
        int positions = (mode - BModeVEPred) * 16;
        for (int index = 0; index < 16; index++) predicted[index] = filtered[SubblockPositions[positions + index]];
    }

    private static byte SubblockDc(byte[] edge) =>
        (byte)((edge[0] + edge[1] + edge[2] + edge[3] + edge[5] + edge[6] + edge[7] + edge[8] + 4) >> 3);

    private static void FilterSubblockEdge(byte[] edge, byte[] filtered) {
        // The edge repeats its outermost pixel at both ends.
        int previous = edge[0], current = edge[0];
        for (int index = 0; index < EdgeLength; index++) {
            int next = edge[Math.Min(EdgeLength - 1, index + 1)];
            filtered[index] = (byte)((previous + 2 * current + next + 2) >> 2);
            if (index < EdgeLength - 1) filtered[Average2At + index] = (byte)((current + next + 1) >> 1);
            previous = current;
            current = next;
        }
        filtered[LowestLeft] = edge[0];
    }
}
