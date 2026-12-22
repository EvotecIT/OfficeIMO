// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    private void EncodeMacroblock(
        OfficeVp8BoolEncoder headerWriter,
        OfficeVp8BoolEncoder tokenWriter,
        int[] probabilities,
        byte[] yPlane,
        byte[] uPlane,
        byte[] vPlane,
        byte[] reconY,
        byte[] reconU,
        byte[] reconV,
        int width,
        int height,
        int mbX,
        int mbY,
        DequantFactors[] dequantSegments,
        int segmentId,
        byte[] y2NzAbove,
        byte[] y2NzCurrent,
        ref byte y2Left,
        byte[] yNzAbove,
        byte[] yNzCurrent,
        byte[] uNzAbove,
        byte[] uNzCurrent,
        byte[] vNzAbove,
        byte[] vNzCurrent,
        int[] aboveSubModes,
        int[] currentSubModes,
        bool segmentationEnabled,
        int[] segmentProbabilities,
        bool enableSkip,
        int skipProbability) {
        // Large images take a while, so cancellation is also seen inside a row.
        if ((mbX & 15) == 0) Checkpoint();
        int lumaX = mbX * MacroblockSize, lumaY = mbY * MacroblockSize;
        int chromaWidth = width / 2, chromaHeight = height / 2;
        int chromaX = lumaX / 2, chromaY = lumaY / 2;
        if (segmentationEnabled) WriteSegmentId(headerWriter, segmentProbabilities, segmentId);
        DequantFactors dequant = dequantSegments[segmentId];
        int yBlockBase = mbX * MacroblockSubBlockCount;

        int y16Mode = ChooseBestY16Mode(yPlane, reconY, width, height, lumaX, lumaY, out int y16Cost);
        bool useY16 = !IsSubblockPredictionCheaper(yPlane, reconY, width, height, lumaX, lumaY, y16Cost);
        int uvMode = ChooseBestUvMode(uPlane, vPlane, reconU, reconV, chromaWidth, chromaHeight, chromaX, chromaY, out int uvCost);

        // A macroblock whose prediction is exact needs no coefficients. 4x4 modes predict from their neighbours, so exact
        // blocks go into the reconstruction as they are found; the blocks chosen so far keep their modes either way.
        int[] blockModes = _macroblockModes;
        byte[] blockPrediction = _blockPrediction;
        int chosenModes = 0;
        bool exact = useY16 && y16Cost == 0;
        if (!useY16) {
            exact = true;
            while (exact && chosenModes < MacroblockSubBlockCount) {
                int x = lumaX + (chosenModes & 3) * BlockSize, y = lumaY + (chosenModes >> 2) * BlockSize;
                blockModes[chosenModes] = ChooseBestBlockMode(yPlane, reconY, width, height, x, y, out int blockCost);
                exact = blockCost == 0;
                // An exact prediction is the source itself.
                if (exact) for (int row = 0; row < BlockSize; row++) Buffer.BlockCopy(yPlane, (y + row) * width + x, reconY, (y + row) * width + x, BlockSize);
                chosenModes++;
            }
        }
        bool skipCoefficients = enableSkip && exact && uvCost == 0;
        if (enableSkip) headerWriter.WriteBool(skipProbability, skipCoefficients);

        if (useY16) {
            WriteKeyframeYMode(headerWriter, y16Mode);
            int subMode = y16Mode switch { 1 => 2, 2 => 3, 3 => 1, _ => 0 };
            for (int block = 0; block < MacroblockSubBlockCount; block++) currentSubModes[yBlockBase + block] = subMode;
            if (skipCoefficients) {
                PredictIntoPlane(reconY, width, height, lumaX, lumaY, MacroblockSize, y16Mode, _macroblockPrediction);
                y2NzCurrent[mbX] = 0;
                y2Left = 0;
                Array.Clear(yNzCurrent, yBlockBase, MacroblockSubBlockCount);
            } else {
                EncodeLumaMacroblockY16(tokenWriter, probabilities, yPlane, reconY, width, height, mbX, mbY, y16Mode, dequant,
                    y2NzAbove, y2NzCurrent, ref y2Left, yNzAbove, yNzCurrent);
            }
        } else {
            WriteKeyframeYMode(headerWriter, YModeBPred);
            // RFC 6386 section 13.3: Y2 context comes from the most recent block
            // in this row/column that has Y2, skipping B_PRED macroblocks.
            y2NzCurrent[mbX] = y2NzAbove[mbX];
            for (int block = 0; block < MacroblockSubBlockCount; block++) {
                int column = block & 3, row = block >> 2;
                int x = lumaX + column * BlockSize, y = lumaY + row * BlockSize;
                int aboveMode = row > 0 ? currentSubModes[yBlockBase + block - 4]
                    : mbY > 0 ? aboveSubModes[yBlockBase + 12 + column] : BModeDcPred;
                int leftMode = column > 0 ? currentSubModes[yBlockBase + block - 1]
                    : mbX > 0 ? currentSubModes[yBlockBase - MacroblockSubBlockCount + block + 3] : BModeDcPred;
                int mode = block < chosenModes ? blockModes[block]
                    : ChooseBestBlockMode(yPlane, reconY, width, height, x, y, out _);
                WriteKeyframeBMode(headerWriter, aboveMode, leftMode, mode);
                currentSubModes[yBlockBase + block] = mode;
                if (skipCoefficients) {
                    yNzCurrent[yBlockBase + block] = 0;
                    continue;
                }
                OfficeVp8Prediction.PredictSubblock(reconY, width, height, x, y, mode, blockPrediction, _scratch);
                int context = GetNonZeroContext(yNzAbove, yNzCurrent, yBlockBase, block, 4, mbX, mbY);
                yNzCurrent[yBlockBase + block] = EncodeBlock(tokenWriter, probabilities, BlockTypeY, context, yPlane, reconY, width,
                    y * width + x, blockPrediction, 0, BlockSize, dequant.Y1Dc, dequant.Y1Ac) ? (byte)1 : (byte)0;
            }
        }

        WriteKeyframeUvMode(headerWriter, uvMode);
        EncodeChromaMacroblock(tokenWriter, probabilities, uPlane, reconU, chromaWidth, chromaHeight, mbX, mbY, uvMode, dequant,
            uNzAbove, uNzCurrent, skipCoefficients);
        EncodeChromaMacroblock(tokenWriter, probabilities, vPlane, reconV, chromaWidth, chromaHeight, mbX, mbY, uvMode, dequant,
            vNzAbove, vNzCurrent, skipCoefficients);
    }

    private void EncodeChromaMacroblock(OfficeVp8BoolEncoder tokenWriter, int[] probabilities, byte[] source, byte[] recon, int width, int height,
        int mbX, int mbY, int mode, DequantFactors dequant, byte[] nzAbove, byte[] nzCurrent, bool skipCoefficients) {
        const int size = MacroblockSize / 2;
        int left = mbX * size, top = mbY * size, blockBase = mbX * MacroblockChromaBlocks;
        byte[] prediction = _macroblockPrediction;
        PredictIntoPlane(recon, width, height, left, top, size, mode, prediction);
        for (int block = 0; block < MacroblockChromaBlocks; block++) {
            if (skipCoefficients) {
                nzCurrent[blockBase + block] = 0;
                continue;
            }
            int column = (block & 1) * BlockSize, row = (block >> 1) * BlockSize;
            int context = GetNonZeroContext(nzAbove, nzCurrent, blockBase, block, 2, mbX, mbY);
            nzCurrent[blockBase + block] = EncodeBlock(tokenWriter, probabilities, BlockTypeUv, context, source, recon, width,
                (top + row) * width + left + column, prediction, row * size + column, size, dequant.UvDc, dequant.UvAc) ? (byte)1 : (byte)0;
        }
    }
}
