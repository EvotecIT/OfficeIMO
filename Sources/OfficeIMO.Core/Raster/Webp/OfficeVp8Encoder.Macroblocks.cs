#if NET10_0_OR_GREATER
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    private const int SubblockCount = 16;
    // Nonzero flags along one side of a macroblock: four luma blocks, two of each chroma plane and the second-order block.
    private const int ContextsPerMacroblock = 9;
    private const int ChromaContexts = 4, SecondOrderContext = 8;
    private const int ChromaBlockCount = 4;
    private const int SubblockModeTrials = 3;
    // The absolute difference of a macroblock from its prediction, in quantizer steps, that counts as detailed.
    private const int DetailedDifference = 60;

    // One entry for each macroblock, written to the first partition once the whole image is coded.
    private readonly byte[] _lumaModes, _chromaModes, _subblockModes;
    private readonly bool[] _skipped;

    // The first partition has a fixed maximum size. This is how much of it, in 1/256 bits, 4x4 modes can still use.
    private long _subblockModeBudget;

    private readonly byte[] _aboveNonZero, _aboveSubblockModes;
    private readonly byte[] _leftNonZero = new byte[ContextsPerMacroblock], _leftSubblockModes = new byte[BlockSize];
    private readonly byte[] _blockAbove = new byte[BlockSize], _blockLeft = new byte[BlockSize];
    private readonly byte[] _chosenModes = new byte[SubblockCount];

    private readonly byte[] _macroblockPrediction = new byte[MacroblockSize * MacroblockSize];
    private readonly byte[] _subblockPredictions = new byte[SubblockModeCount * CoefficientsPerBlock];
    private readonly int[] _blockModeCosts = new int[OfficeVp8Prediction.BlockModeCount];
    private readonly int[] _subblockCosts = new int[SubblockModeCount];
    private readonly int[] _coefficients = new int[SubblockCount * CoefficientsPerBlock];
    private readonly int[] _bestCoefficients = new int[CoefficientsPerBlock];
    private readonly int[] _candidateCoefficients = new int[CoefficientsPerBlock];
    private readonly int[] _secondOrder = new int[CoefficientsPerBlock];
    private readonly int[] _estimatedLevels = new int[CoefficientsPerBlock];
    private readonly int[] _dequantized = new int[CoefficientsPerBlock];
    // Levels in zigzag order. The second-order block follows the 16 blocks of a whole-macroblock prediction.
    private readonly short[] _macroblockLevels = new short[(SubblockCount + 1) * CoefficientsPerBlock];
    private readonly short[] _subblockLevels = new short[SubblockCount * CoefficientsPerBlock];
    private readonly short[] _chromaLevels = new short[2 * ChromaBlockCount * CoefficientsPerBlock];

    private void EncodeMacroblock(int column, int row) {
        int macroblock = row * _columns + column;
        int x = column * MacroblockSize, y = row * MacroblockSize;
        if (_tokenCount > _tokens.Length - MaximumMacroblockTokens) FlushTokens();

        int mode = ChooseMacroblockMode(x, y);
        int difference = _blockModeCosts[mode];
        bool coded = false, secondOrder = false, subblocks = false;
        // Nothing beats a prediction that already is the source, and a macroblock far from its prediction is nearly
        // always coded in 4x4 blocks, so neither compares both ways.
        bool allowSubblocks = difference > 0 && _subblockModeBudget > 0;
        bool compare = !allowSubblocks || difference <= DetailedDifference * _lumaQuantizer.Ac;
        long cost = long.MaxValue;
        if (difference > 0 && compare) {
            coded = QuantizeMacroblock(column, x, y, out secondOrder, out cost);
            cost += _rateWeight * LumaModeCosts[mode];
        }
        if (allowSubblocks) subblocks = TryPredictSubblocks(column, x, y, cost, ref coded);
        if (subblocks) {
            mode = LumaModeSubblocks;
        } else {
            if (difference == 0) Array.Clear(_macroblockLevels, 0, _macroblockLevels.Length);
            ReconstructMacroblock(x, y);
            byte subblockMode = OfficeVp8Prediction.GetEquivalentSubblockMode(mode);
            for (int block = 0; block < SubblockCount; block++) _chosenModes[block] = subblockMode;
        }
        int chromaMode = EncodeChroma(column, x / 2, y / 2, out bool chromaCoded);

        _lumaModes[macroblock] = (byte)mode;
        _chromaModes[macroblock] = (byte)chromaMode;
        _skipped[macroblock] = !coded && !chromaCoded;
        Buffer.BlockCopy(_chosenModes, 0, _subblockModes, macroblock * SubblockCount, SubblockCount);
        for (int index = 0; index < BlockSize; index++) {
            _aboveSubblockModes[column * BlockSize + index] = _chosenModes[12 + index];
            _leftSubblockModes[index] = _chosenModes[4 * index + 3];
        }
        RecordMacroblock(column, subblocks, secondOrder, _skipped[macroblock]);
    }

    private int ChooseMacroblockMode(int x, int y) {
        Array.Clear(_blockModeCosts, 0, _blockModeCosts.Length);
        AddBlockModeCosts(_sourceY, _reconstructedY, _width, _height, x, y, MacroblockSize);
        int mode = PickBlockMode(LumaModeCosts);
        OfficeVp8Prediction.PredictBlock(_reconstructedY, _width, _height, x, y, MacroblockSize, mode, _macroblockPrediction, _scratch);
        return mode;
    }

    private void AddBlockModeCosts(byte[] source, byte[] reconstructed, int width, int height, int x, int y, int size) {
        OfficeVp8Prediction.LoadBlockEdges(reconstructed, width, height, x, y, size, _scratch, out int dc, out int corner);
        OfficeVp8Prediction.AddBlockCosts(source, y * width + x, width, size, _scratch, dc, corner, _blockModeCosts);
    }

    private int PickBlockMode(int[] modeCosts) {
        int best = 0;
        long bestCost = long.MaxValue;
        for (int mode = 0; mode < _blockModeCosts.Length; mode++) {
            long cost = ((long)_blockModeCosts[mode] << 8) + (long)_screeningWeight * modeCosts[mode];
            if (cost >= bestCost) continue;
            best = mode;
            bestCost = cost;
        }
        return best;
    }

    /// <summary>Quantizes the luma of a macroblock predicted as a whole and returns whether any level is not zero.</summary>
    private bool QuantizeMacroblock(int column, int x, int y, out bool secondOrder, out long cost) {
        int[] coefficients = _coefficients;
        for (int block = 0; block < SubblockCount; block++) {
            int across = (block & 3) * BlockSize, down = (block >> 2) * BlockSize;
            ForwardTransform(_sourceY, (y + down) * _width + x + across, _width, _macroblockPrediction, down * MacroblockSize + across,
                MacroblockSize, coefficients, block * CoefficientsPerBlock);
        }
        ForwardWalshTransform(coefficients, _secondOrder);
        int above = column * ContextsPerMacroblock;
        secondOrder = QuantizeBlock(_secondOrder, 0, OfficeVp8Tables.LumaSecondOrder, 0,
            _aboveNonZero[above + SecondOrderContext] + _leftNonZero[SecondOrderContext], _secondOrderQuantizer, _rateWeight,
            SecondOrderErrorShift, _macroblockLevels, SubblockCount * CoefficientsPerBlock, out cost);
        bool coded = secondOrder;
        LoadLumaContexts(above);
        for (int block = 0; block < SubblockCount; block++) {
            int across = block & 3, down = block >> 2;
            bool nonZero = QuantizeBlock(coefficients, block * CoefficientsPerBlock, OfficeVp8Tables.LumaAc, 1,
                _blockAbove[across] + _blockLeft[down], _lumaQuantizer, _rateWeight, ErrorShift, _macroblockLevels, block * CoefficientsPerBlock, out long blockCost);
            _blockAbove[across] = _blockLeft[down] = nonZero ? (byte)1 : (byte)0;
            coded |= nonZero;
            cost += blockCost;
        }
        return coded;
    }

    private void LoadLumaContexts(int above) {
        Buffer.BlockCopy(_aboveNonZero, above, _blockAbove, 0, BlockSize);
        Buffer.BlockCopy(_leftNonZero, 0, _blockLeft, 0, BlockSize);
    }

    private void ReconstructMacroblock(int x, int y) {
        int[] values = _dequantized;
        for (int index = 0; index < CoefficientsPerBlock; index++) {
            values[ZigZag[index]] = _macroblockLevels[SubblockCount * CoefficientsPerBlock + index] *
                (index == 0 ? _secondOrderQuantizer.Dc : _secondOrderQuantizer.Ac);
        }
        int[] blockDc = _scratch.Y2Dc;
        OfficeVp8Transform.InverseWalshTransform4x4(values, _scratch.TransformTemp, blockDc);
        for (int block = 0; block < SubblockCount; block++) {
            int across = (block & 3) * BlockSize, down = (block >> 2) * BlockSize;
            ReconstructBlock(_macroblockLevels, block * CoefficientsPerBlock, _lumaQuantizer, blockDc[block], _macroblockPrediction,
                down * MacroblockSize + across, MacroblockSize, _reconstructedY, (y + down) * _width + x + across, _width);
        }
    }

    /// <summary>
    /// Predicts each 4x4 luma block on its own, and gives up as soon as that costs as much as the whole macroblock.
    /// Every block predicts from the ones before it, so blocks are reconstructed as they are chosen.
    /// </summary>
    private bool TryPredictSubblocks(int column, int x, int y, long limit, ref bool coded) {
        bool anyCoded = false;
        int modeCost = 0;
        long total = _rateWeight * LumaModeCosts[LumaModeSubblocks];
        if (limit <= total + _rateWeight * SubblockCount * MinimumSubblockModeCost) return false;
        LoadLumaContexts(column * ContextsPerMacroblock);
        for (int block = 0; block < SubblockCount; block++) {
            int across = block & 3, down = block >> 2;
            int aboveMode = down > 0 ? _chosenModes[block - 4] : _aboveSubblockModes[column * BlockSize + across];
            int leftMode = across > 0 ? _chosenModes[block - 1] : _leftSubblockModes[down];
            int modeCosts = (aboveMode * SubblockModeCount + leftMode) * SubblockModeCount;
            int blockX = x + across * BlockSize, blockY = y + down * BlockSize, position = blockY * _width + blockX;
            int context = _blockAbove[across] + _blockLeft[down];
            int mode = ChooseSubblockMode(blockX, blockY, position, context, modeCosts);
            bool nonZero = QuantizeBlock(_bestCoefficients, 0, OfficeVp8Tables.LumaWithDc, 0, context, _lumaQuantizer, _rateWeight, ErrorShift,
                _subblockLevels, block * CoefficientsPerBlock, out long cost);
            total += cost + _rateWeight * SubblockModeCosts[modeCosts + mode];
            if (total >= limit) return false;
            _chosenModes[block] = (byte)mode;
            _blockAbove[across] = _blockLeft[down] = nonZero ? (byte)1 : (byte)0;
            anyCoded |= nonZero;
            modeCost += SubblockModeCosts[modeCosts + mode];
            ReconstructBlock(_subblockLevels, block * CoefficientsPerBlock, _lumaQuantizer, null, _subblockPredictions,
                mode * CoefficientsPerBlock, BlockSize, _reconstructedY, position, _width);
        }
        coded = anyCoded;
        _subblockModeBudget -= modeCost;
        return true;
    }

    /// <summary>Codes the modes with the closest predictions and leaves the coefficients of the cheapest.</summary>
    private int ChooseSubblockMode(int x, int y, int position, int context, int modeCosts) {
        OfficeVp8Prediction.LoadSubblockEdge(_reconstructedY, _width, _height, x, y, _scratch.SubblockEdge);
        int[] costs = _subblockCosts;
        OfficeVp8Prediction.PredictSubblockModes(_sourceY, position, _width, _scratch, _subblockPredictions, costs);
        for (int mode = 0; mode < costs.Length; mode++) {
            costs[mode] = (costs[mode] << 8) + _screeningWeight * SubblockModeCosts[modeCosts + mode];
        }
        int chosen = 0;
        long chosenCost = long.MaxValue, worthTrying = 0;
        for (int trial = 0; trial < SubblockModeTrials; trial++) {
            int mode = 0;
            for (int other = 1; other < costs.Length; other++) if (costs[other] < costs[mode]) mode = other;
            if (trial == 0) worthTrying = costs[mode] + (long)costs[mode] / 2;
            else if (costs[mode] > worthTrying) break;
            costs[mode] = int.MaxValue;
            ForwardTransform(_sourceY, position, _width, _subblockPredictions, mode * CoefficientsPerBlock, BlockSize, _candidateCoefficients, 0);
            long cost = EstimateBlock(_candidateCoefficients, OfficeVp8Tables.LumaWithDc, context, _lumaQuantizer) +
                _rateWeight * SubblockModeCosts[modeCosts + mode];
            if (cost >= chosenCost) continue;
            chosen = mode;
            chosenCost = cost;
            Array.Copy(_candidateCoefficients, _bestCoefficients, CoefficientsPerBlock);
        }
        return chosen;
    }

    private int EncodeChroma(int column, int x, int y, out bool coded) {
        const int size = MacroblockSize / 2;
        int width = _width / 2, height = _height / 2;
        Array.Clear(_blockModeCosts, 0, _blockModeCosts.Length);
        AddBlockModeCosts(_sourceU, _reconstructedU, width, height, x, y, size);
        AddBlockModeCosts(_sourceV, _reconstructedV, width, height, x, y, size);
        int mode = PickBlockMode(ChromaModeCosts);
        bool exact = _blockModeCosts[mode] == 0;
        if (exact) Array.Clear(_chromaLevels, 0, _chromaLevels.Length);
        coded = false;
        for (int plane = 0; plane < 2; plane++) {
            byte[] source = plane == 0 ? _sourceU : _sourceV, reconstructed = plane == 0 ? _reconstructedU : _reconstructedV;
            OfficeVp8Prediction.PredictBlock(reconstructed, width, height, x, y, size, mode, _macroblockPrediction, _scratch);
            int side = ChromaContexts + 2 * plane, above = column * ContextsPerMacroblock + side;
            for (int block = 0; block < ChromaBlockCount; block++) {
                int across = block & 1, down = block >> 1;
                int predictedAt = (down * size + across) * BlockSize, position = (y + down * BlockSize) * width + x + across * BlockSize;
                int levelsAt = (plane * ChromaBlockCount + block) * CoefficientsPerBlock;
                bool nonZero = false;
                if (!exact) {
                    ForwardTransform(source, position, width, _macroblockPrediction, predictedAt, size, _coefficients, 0);
                    // The flags of the neighbouring macroblocks are only updated when this one is recorded.
                    int aboveContext = down > 0 ? _blockAbove[across] : _aboveNonZero[above + across];
                    int leftContext = across > 0 ? _blockLeft[down] : _leftNonZero[side + down];
                    nonZero = QuantizeBlock(_coefficients, 0, OfficeVp8Tables.Chroma, 0, aboveContext + leftContext, _chromaQuantizer,
                        _chromaRateWeight, ErrorShift, _chromaLevels, levelsAt, out _);
                }
                _blockAbove[across] = _blockLeft[down] = nonZero ? (byte)1 : (byte)0;
                coded |= nonZero;
                ReconstructBlock(_chromaLevels, levelsAt, _chromaQuantizer, null, _macroblockPrediction, predictedAt, size, reconstructed, position, width);
            }
        }
        return mode;
    }

    /// <summary>Adds the decoded residual to the prediction, as every decoder will.</summary>
    private void ReconstructBlock(short[] levels, int levelsAt, in Quantizer quantizer, int? dc, byte[] predicted, int predictedAt,
        int predictedStride, byte[] reconstructed, int position, int stride) {
        int[] values = _dequantized, residual = _scratch.TransformOutput;
        int any = 0;
        for (int index = 1; index < CoefficientsPerBlock; index++) {
            int level = levels[levelsAt + index];
            any |= level;
            values[ZigZag[index]] = level * quantizer.Ac;
        }
        values[0] = dc ?? levels[levelsAt] * quantizer.Dc;
        if (any == 0) {
            // Every sample of a block without AC coefficients takes the same value.
            int value = (values[0] + 4) >> 3;
            for (int index = 0; index < residual.Length; index++) residual[index] = value;
        } else {
            OfficeVp8Transform.InverseTransform4x4(values, _scratch.TransformTemp, residual);
        }
#if NET10_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            AddResidualVector(predicted.AsSpan(predictedAt, 3 * predictedStride + 4), predictedStride, residual,
                reconstructed.AsSpan(position, 3 * stride + 4), stride);
            return;
        }
#endif
        for (int row = 0; row < BlockSize; row++) {
            int at = position + row * stride, from = predictedAt + row * predictedStride, to = row * BlockSize;
            reconstructed[at] = ClampToByte(predicted[from] + residual[to]);
            reconstructed[at + 1] = ClampToByte(predicted[from + 1] + residual[to + 1]);
            reconstructed[at + 2] = ClampToByte(predicted[from + 2] + residual[to + 2]);
            reconstructed[at + 3] = ClampToByte(predicted[from + 3] + residual[to + 3]);
        }
    }

#if NET10_0_OR_GREATER
    private static void AddResidualVector(ReadOnlySpan<byte> predicted, int predictedStride, ReadOnlySpan<int> residual,
        Span<byte> reconstructed, int stride) {
        Vector128<byte> prediction = Vector128.Create(
            MemoryMarshal.Read<uint>(predicted),
            MemoryMarshal.Read<uint>(predicted[predictedStride..]),
            MemoryMarshal.Read<uint>(predicted[(2 * predictedStride)..]),
            MemoryMarshal.Read<uint>(predicted[(3 * predictedStride)..])).AsByte();
        Vector128<short> upper = Vector128.WidenLower(prediction).AsInt16() +
            Vector128.Narrow(Vector128.Create(residual), Vector128.Create(residual[4..]));
        Vector128<short> lower = Vector128.WidenUpper(prediction).AsInt16() +
            Vector128.Narrow(Vector128.Create(residual[8..]), Vector128.Create(residual[12..]));
        Vector128<short> maximum = Vector128.Create((short)255);
        Vector128<uint> rows = Vector128.Narrow(
            Vector128.Min(Vector128.Max(upper, Vector128<short>.Zero), maximum).AsUInt16(),
            Vector128.Min(Vector128.Max(lower, Vector128<short>.Zero), maximum).AsUInt16()).AsUInt32();
        for (int row = 0; row < BlockSize; row++) MemoryMarshal.Write(reconstructed[(row * stride)..], rows.GetElement(row));
    }
#endif

    private void RecordMacroblock(int column, bool subblocks, bool secondOrder, bool skipped) {
        int above = column * ContextsPerMacroblock;
        if (!subblocks) {
            // Blocks predicted on their own have no second-order block and leave its flags as they were (RFC 6386 section 13.3).
            if (!skipped) {
                RecordBlock(OfficeVp8Tables.LumaSecondOrder, _aboveNonZero[above + SecondOrderContext] + _leftNonZero[SecondOrderContext], 0,
                    _macroblockLevels, SubblockCount * CoefficientsPerBlock);
            }
            _aboveNonZero[above + SecondOrderContext] = _leftNonZero[SecondOrderContext] = secondOrder ? (byte)1 : (byte)0;
        }
        RecordPlane(subblocks ? OfficeVp8Tables.LumaWithDc : OfficeVp8Tables.LumaAc, above, 0, BlockSize,
            subblocks ? _subblockLevels : _macroblockLevels, 0, skipped);
        for (int plane = 0; plane < 2; plane++) {
            RecordPlane(OfficeVp8Tables.Chroma, above, ChromaContexts + 2 * plane, 2, _chromaLevels,
                plane * ChromaBlockCount * CoefficientsPerBlock, skipped);
        }
    }

    private void RecordPlane(int blockType, int above, int side, int across, short[] levels, int levelsAt, bool skipped) {
        if (skipped) {
            Array.Clear(_aboveNonZero, above + side, across);
            Array.Clear(_leftNonZero, side, across);
            return;
        }
        int first = blockType == OfficeVp8Tables.LumaAc ? 1 : 0;
        for (int block = 0; block < across * across; block++, levelsAt += CoefficientsPerBlock) {
            int aboveAt = above + side + block % across, leftAt = side + block / across;
            bool nonZero = RecordBlock(blockType, _aboveNonZero[aboveAt] + _leftNonZero[leftAt], first, levels, levelsAt);
            _aboveNonZero[aboveAt] = _leftNonZero[leftAt] = nonZero ? (byte)1 : (byte)0;
        }
    }
}
