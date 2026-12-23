// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    private void EncodeLumaMacroblockY16(
        OfficeVp8BoolEncoder tokenWriter,
        int[] probabilities,
        byte[] yPlane,
        byte[] reconY,
        int width,
        int height,
        int mbX,
        int mbY,
        int mode,
        DequantFactors dequant,
        byte[] y2NzAbove,
        byte[] y2NzCurrent,
        ref byte y2Left,
        byte[] yNzAbove,
        byte[] yNzCurrent) {
        int x = mbX * MacroblockSize, y = mbY * MacroblockSize;
        int yBlockBase = mbX * MacroblockSubBlockCount;
        byte[] prediction = _macroblockPrediction;
        OfficeVp8Prediction.PredictBlock(reconY, width, height, x, y, MacroblockSize, mode, prediction, _scratch);
        double[] dcValues = _blocksDcValues, coefficients = _blocksCoeffs;
        int[] residual = _blocksResidual, yQuant = _blocksYQuant;

        for (int block = 0; block < MacroblockSubBlockCount; block++) {
            int column = (block & 3) * BlockSize, row = (block >> 2) * BlockSize;
            FillResidual(yPlane, (y + row) * width + x + column, width, prediction, row * MacroblockSize + column, MacroblockSize, residual);
            ForwardTransform(residual, _transformTemporaryDouble, coefficients);
            dcValues[block] = coefficients[0];
            int offset = block * CoefficientsPerBlock;
            yQuant[offset] = 0;
            for (int index = 1; index < CoefficientsPerBlock; index++) {
                yQuant[offset + index] = Quantize(coefficients[index], dequant.Y1Ac);
            }
        }

        ComputeWalshCoefficients(dcValues, coefficients);
        int[] y2Quant = _blocksY2Quant;
        for (int index = 0; index < CoefficientsPerBlock; index++) {
            y2Quant[index] = Quantize(coefficients[index], index == 0 ? dequant.Y2Dc : dequant.Y2Ac);
        }

        int y2Context = y2Left + (mbY > 0 ? y2NzAbove[mbX] : 0);
        y2Left = EncodeBlockCoefficients(tokenWriter, probabilities, BlockTypeY2, y2Context, y2Quant, 0) ? (byte)1 : (byte)0;
        y2NzCurrent[mbX] = y2Left;

        for (int block = 0; block < MacroblockSubBlockCount; block++) {
            int context = GetNonZeroContext(yNzAbove, yNzCurrent, yBlockBase, block, 4, mbX, mbY);
            yNzCurrent[yBlockBase + block] = EncodeBlockCoefficients(tokenWriter, probabilities, OfficeVp8Tables.LumaAc,
                context, yQuant, block * CoefficientsPerBlock) ? (byte)1 : (byte)0;
        }

        for (int index = 0; index < CoefficientsPerBlock; index++) {
            y2Quant[index] *= index == 0 ? dequant.Y2Dc : dequant.Y2Ac;
        }
        int[] blockDc = _blocksY2Dc;
        OfficeVp8Transform.InverseWalshTransform4x4(y2Quant, _scratch.TransformTemp, blockDc);
        int[] dequantized = _blocksDequantCoeffs;
        for (int block = 0; block < MacroblockSubBlockCount; block++) {
            int column = (block & 3) * BlockSize, row = (block >> 2) * BlockSize;
            int offset = block * CoefficientsPerBlock;
            dequantized[0] = blockDc[block];
            for (int index = 1; index < CoefficientsPerBlock; index++) dequantized[index] = yQuant[offset + index] * dequant.Y1Ac;
            UpdateReconstruction(reconY, (y + row) * width + x + column, width, prediction, row * MacroblockSize + column, MacroblockSize,
                ReconstructBlock(dequantized, yNzCurrent[yBlockBase + block] == 0));
        }
    }

    private bool EncodeBlock(
        OfficeVp8BoolEncoder tokenWriter,
        int[] probabilities,
        int blockType,
        int context,
        byte[] source,
        byte[] recon,
        int stride,
        int position,
        byte[] prediction,
        int predictionAt,
        int predictionStride,
        int dequantDc,
        int dequantAc) {
        int[] residual = _blocksResidual;
        FillResidual(source, position, stride, prediction, predictionAt, predictionStride, residual);
        double[] coefficients = _blocksCoeffs;
        ForwardTransform(residual, _transformTemporaryDouble, coefficients);

        int[] quantized = _blocksDequantCoeffs;
        quantized[0] = Quantize(coefficients[0], dequantDc);
        for (int index = 1; index < CoefficientsPerBlock; index++) quantized[index] = Quantize(coefficients[index], dequantAc);
        bool hasNonZero = EncodeBlockCoefficients(tokenWriter, probabilities, blockType, context, quantized, 0);

        quantized[0] *= dequantDc;
        for (int index = 1; index < CoefficientsPerBlock; index++) quantized[index] *= dequantAc;
        UpdateReconstruction(recon, position, stride, prediction, predictionAt, predictionStride, ReconstructBlock(quantized, !hasNonZero));
        return hasNonZero;
    }

    // How many of the blocks above and to the left had coefficients; planes are two or four blocks across.
    private static int GetNonZeroContext(byte[] above, byte[] current, int blockBase, int block, int across, int mbX, int mbY) {
        int column = block % across, row = block / across;
        int context = 0;
        if (row > 0) context += current[blockBase + block - across];
        else if (mbY > 0) context += above[blockBase + across * (across - 1) + column];
        if (column > 0) context += current[blockBase + block - 1];
        else if (mbX > 0) context += current[blockBase - across * across + row * across + across - 1];
        return context;
    }

    private int[] ReconstructBlock(int[] coefficients, bool onlyDc) {
        int[] output = _scratch.TransformOutput;
        if (onlyDc) {
            // Every sample of a block without AC coefficients takes the same value.
            int value = unchecked((short)(((short)coefficients[0] + 4) >> 3));
            for (int index = 0; index < output.Length; index++) output[index] = value;
        } else {
            OfficeVp8Transform.InverseTransform4x4(coefficients, _scratch.TransformTemp, output);
        }
        return output;
    }
}
