// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    // Every plane is padded to whole macroblocks, so blocks always lie inside it.
    private int ChooseBestBlockMode(byte[] source, byte[] recon, int width, int height, int x, int y, out int bestCost) {
        OfficeVp8Prediction.LoadSubblockEdge(recon, width, height, x, y, _scratch.SubblockEdge);
        return OfficeVp8Prediction.ChooseSubblockMode(source, y * width + x, width, _scratch, out bestCost);
    }

    private int ChooseBestY16Mode(byte[] source, byte[] recon, int width, int height, int x, int y, out int bestCost) {
        int[] costs = _predictionModeCosts;
        Array.Clear(costs, 0, costs.Length);
        AddBlockCosts(source, recon, width, height, x, y, MacroblockSize, costs);
        return PickCheapestMode(costs, out bestCost);
    }

    private int ChooseBestUvMode(byte[] uPlane, byte[] vPlane, byte[] reconU, byte[] reconV, int width, int height,
        int x, int y, out int bestCost) {
        int[] costs = _predictionModeCosts;
        Array.Clear(costs, 0, costs.Length);
        AddBlockCosts(uPlane, reconU, width, height, x, y, MacroblockSize / 2, costs);
        AddBlockCosts(vPlane, reconV, width, height, x, y, MacroblockSize / 2, costs);
        return PickCheapestMode(costs, out bestCost);
    }

    private void AddBlockCosts(byte[] source, byte[] recon, int width, int height, int x, int y, int size, int[] costs) {
        OfficeVp8Prediction.LoadBlockEdges(recon, width, height, x, y, size, _scratch, out int dc, out int corner);
        OfficeVp8Prediction.AddBlockCosts(source, y * width + x, width, size, _scratch, dc, corner, costs);
    }

    private static int PickCheapestMode(int[] costs, out int bestCost) {
        int best = 0;
        for (int mode = 1; mode < costs.Length; mode++) {
            if (costs[mode] < costs[best]) best = mode;
        }
        bestCost = costs[best];
        return best;
    }

    /// <summary>
    /// Whether 4x4 prediction is estimated to beat the 16x16 cost. The estimate reads the reconstruction before this
    /// macroblock is coded, so its own pixels still count as zero: the two middle columns below the first row see only
    /// zeros, and every mode then costs them the sum of their samples. Those blocks come first because they usually settle it.
    /// </summary>
    private bool IsSubblockPredictionCheaper(byte[] source, byte[] recon, int width, int height, int x, int y, int y16Cost) {
        long cost = 0;
        for (int row = BlockSize; row < MacroblockSize; row++) {
            int at = (y + row) * width + x + BlockSize;
            for (int column = 0; column < 2 * BlockSize; column++) cost += source[at + column];
        }
        if (cost >= y16Cost) return false;
        for (int block = 0; block < MacroblockSubBlockCount; block++) {
            int column = block & 3, row = block >> 2;
            if (row > 0 && column is 1 or 2) continue;
            ChooseBestBlockMode(source, recon, width, height, x + column * BlockSize, y + row * BlockSize, out int blockCost);
            cost += blockCost;
            if (cost >= y16Cost) return false;
        }
        return true;
    }

    private static void FillResidual(byte[] source, int position, int stride, byte[] predicted, int predictedAt, int predictedStride,
        int[] residual) {
        for (int row = 0; row < BlockSize; row++) {
            int at = position + row * stride, from = predictedAt + row * predictedStride, to = row * BlockSize;
            residual[to] = source[at] - predicted[from];
            residual[to + 1] = source[at + 1] - predicted[from + 1];
            residual[to + 2] = source[at + 2] - predicted[from + 2];
            residual[to + 3] = source[at + 3] - predicted[from + 3];
        }
    }

    private static void UpdateReconstruction(byte[] recon, int position, int stride, byte[] predicted, int predictedAt, int predictedStride,
        int[] residual) {
        for (int row = 0; row < BlockSize; row++) {
            int at = position + row * stride, from = predictedAt + row * predictedStride, to = row * BlockSize;
            recon[at] = ClampToByte(predicted[from] + residual[to]);
            recon[at + 1] = ClampToByte(predicted[from + 1] + residual[to + 1]);
            recon[at + 2] = ClampToByte(predicted[from + 2] + residual[to + 2]);
            recon[at + 3] = ClampToByte(predicted[from + 3] + residual[to + 3]);
        }
    }
}
