// Scratch belongs to one encoding operation and never escapes the encoder.
namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    private readonly byte[] _macroblockPrediction = new byte[MacroblockSize * MacroblockSize];
    private readonly byte[] _blockPrediction = new byte[BlockSize * BlockSize];
    private readonly int[] _predictionModeCosts = new int[OfficeVp8Prediction.BlockModeCount];
    private readonly int[] _macroblockModes = new int[MacroblockSubBlockCount];
    private readonly double[] _blocksDcValues = new double[MacroblockSubBlockCount];
    private readonly int[] _blocksYQuant = new int[MacroblockSubBlockCount * CoefficientsPerBlock];
    private readonly int[] _blocksResidual = new int[CoefficientsPerBlock];
    private readonly double[] _blocksCoeffs = new double[CoefficientsPerBlock];
    private readonly int[] _blocksDequantCoeffs = new int[CoefficientsPerBlock];
    private readonly int[] _blocksY2Quant = new int[CoefficientsPerBlock];
    private readonly int[] _blocksY2Dc = new int[CoefficientsPerBlock];
    private readonly double[] _transformTemporaryDouble = new double[16];
}
