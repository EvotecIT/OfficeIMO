namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    private const int LumaModeCount = 5;
    private const int SubblockModeCount = 10;
    private const int LumaModeSubblocks = 4;

    // For every mode, the branches from the root of its tree: the probability's position and the direction taken.
    private static readonly byte[][] LumaModePaths = CreatePaths(OfficeVp8Tables.KeyframeYModeTree, LumaModeCount);
    private static readonly byte[][] ChromaModePaths = CreatePaths(OfficeVp8Tables.UvModeTree, OfficeVp8Prediction.BlockModeCount);
    private static readonly byte[][] SubblockModePaths = CreatePaths(OfficeVp8Tables.BModeTree, SubblockModeCount);

    private static readonly int[] LumaModeCosts = CreateModeCosts(LumaModePaths, OfficeVp8Tables.KeyframeYModeProbs);
    private static readonly int[] ChromaModeCosts = CreateModeCosts(ChromaModePaths, OfficeVp8Tables.KeyframeUvModeProbs);
    /// <summary>Costs of the 4x4 modes, ten for each pair of modes above and to the left.</summary>
    private static readonly int[] SubblockModeCosts = CreateModeCosts(SubblockModePaths, OfficeVp8Tables.KeyframeBModeProbs);
    private static readonly int MinimumSubblockModeCost = SubblockModeCosts.Min();

    private static byte[][] CreatePaths(int[] tree, int modes) {
        var paths = new byte[modes][];
        Visit(0, new List<byte>());
        return paths;

        void Visit(int node, List<byte> path) {
            for (int bit = 0; bit < 2; bit++) {
                var next = new List<byte>(path) { (byte)(node | bit) };
                int target = tree[node + bit];
                if (target <= 0) paths[-target] = next.ToArray();
                else Visit(target, next);
            }
        }
    }

    private static int[] CreateModeCosts(byte[][] paths, byte[] probabilities) {
        int nodes = paths.Length - 1, contexts = probabilities.Length / nodes;
        var costs = new int[contexts * paths.Length];
        for (int context = 0; context < contexts; context++) {
            for (int mode = 0; mode < paths.Length; mode++) {
                foreach (byte step in paths[mode]) {
                    costs[context * paths.Length + mode] += BranchCost(probabilities[context * nodes + (step >> 1)], step & 1);
                }
            }
        }
        return costs;
    }

    private static void WriteMode(OfficeVp8BoolEncoder writer, byte[] path, byte[] probabilities, int offset = 0) {
        foreach (byte step in path) writer.WriteBool(probabilities[offset + (step >> 1)], (step & 1) != 0);
    }

    private void WriteFrameHeader(OfficeVp8BoolEncoder writer, int quantizerIndex) {
        writer.WriteLiteral(0, 1); // color space
        writer.WriteLiteral(0, 1); // clamping required
        writer.WriteLiteral(0, 1); // no segments
        writer.WriteLiteral(0, 1); // normal loop filter
        writer.WriteLiteral(GetLoopFilterLevel(quantizerIndex), 6);
        writer.WriteLiteral(0, 3); // sharpness
        writer.WriteLiteral(0, 1); // no loop filter deltas
        writer.WriteLiteral(0, 2); // one token partition
        writer.WriteLiteral(quantizerIndex, 7);
        writer.WriteLiteral(0, 5); // no quantizer deltas
        writer.WriteLiteral(0, 1); // probabilities are not kept for another frame
        for (int index = 0; index < ProbabilityCount; index++) {
            bool changed = _probabilities[index] != OfficeVp8Tables.DefaultCoeffProbs[index];
            writer.WriteBool(OfficeVp8Tables.CoeffUpdateProbs[index], changed);
            if (changed) writer.WriteLiteral(_probabilities[index], 8);
        }
    }

    private void WriteMacroblockHeaders(OfficeVp8BoolEncoder writer) {
        int coded = 0;
        foreach (bool skipped in _skipped) if (!skipped) coded++;
        int codedProbability = FitProbability(coded, _skipped.Length - coded);
        writer.WriteLiteral(1, 1);
        writer.WriteLiteral(codedProbability, 8);

        var above = _aboveSubblockModes;
        var left = _leftSubblockModes;
        Array.Clear(above, 0, above.Length);
        for (int row = 0; row < _rows; row++) {
            _cancellationToken.ThrowIfCancellationRequested();
            Array.Clear(left, 0, left.Length);
            for (int column = 0; column < _columns; column++) {
                int macroblock = row * _columns + column, mode = _lumaModes[macroblock];
                writer.WriteBool(codedProbability, _skipped[macroblock]);
                WriteMode(writer, LumaModePaths[mode], OfficeVp8Tables.KeyframeYModeProbs);
                for (int block = 0; block < SubblockCount; block++) {
                    int across = column * BlockSize + (block & 3), down = block >> 2;
                    byte subblockMode = _subblockModes[macroblock * SubblockCount + block];
                    if (mode == LumaModeSubblocks) {
                        WriteMode(writer, SubblockModePaths[subblockMode], OfficeVp8Tables.KeyframeBModeProbs,
                            (above[across] * SubblockModeCount + left[down]) * (SubblockModeCount - 1));
                    }
                    above[across] = left[down] = subblockMode;
                }
                WriteMode(writer, ChromaModePaths[_chromaModes[macroblock]], OfficeVp8Tables.KeyframeUvModeProbs);
            }
        }
    }
}
