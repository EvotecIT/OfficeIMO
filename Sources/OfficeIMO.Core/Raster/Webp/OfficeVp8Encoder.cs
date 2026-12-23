// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

namespace OfficeIMO.Drawing;

/// <summary>
/// Managed VP8 key-frame encoder. Prediction modes and coefficients are chosen by their cost in bits and squared
/// error, and the coefficient probabilities are fitted to the image before anything is written.
/// </summary>
internal sealed partial class OfficeVp8Encoder {
    private const int BlockSize = 4;
    private const int MacroblockSize = 16;
    private const int CoefficientsPerBlock = 16;
    private const int MaximumFirstPartitionBytes = 0x7FFFF;

    private readonly CancellationToken _cancellationToken;
    private readonly Action<OfficeRasterEncodingCheckpoint>? _checkpointObserver;
    private readonly OfficeVp8DecodeScratch _scratch = new OfficeVp8DecodeScratch();
    private readonly int _width, _height, _columns, _rows;
    private readonly byte[] _sourceY, _sourceU, _sourceV;
    private readonly byte[] _reconstructedY, _reconstructedU, _reconstructedV;
    private readonly OfficeVp8BoolEncoder _tokenWriter;

    private OfficeVp8Encoder(byte[] rgba, int width, int height, bool hasAlpha, int maximumPayloadBytes, OfficeVp8EncodingMemory memory,
        CancellationToken cancellationToken, Action<OfficeRasterEncodingCheckpoint>? checkpointObserver) {
        _cancellationToken = cancellationToken;
        _checkpointObserver = checkpointObserver;
        Checkpoint();
        _columns = (width + MacroblockSize - 1) / MacroblockSize;
        _rows = (height + MacroblockSize - 1) / MacroblockSize;
        _width = _columns * MacroblockSize;
        _height = _rows * MacroblockSize;
        ConvertRgbaToYuv420(rgba, width, height, width * 4, hasAlpha, _width, _height, out _sourceY, out _sourceU, out _sourceV);
        _reconstructedY = new byte[_sourceY.Length];
        _reconstructedU = new byte[_sourceU.Length];
        _reconstructedV = new byte[_sourceV.Length];

        int macroblocks = _columns * _rows;
        _lumaModes = new byte[macroblocks];
        _chromaModes = new byte[macroblocks];
        _skipped = new bool[macroblocks];
        _subblockModes = new byte[macroblocks * SubblockCount];
        // Every macroblock keeps a byte for its other modes and flags, and the frame header takes at most a few kilobytes.
        _subblockModeBudget = (MaximumFirstPartitionBytes - 8192L - macroblocks) * 8 * 256;
        _aboveNonZero = new byte[_columns * ContextsPerMacroblock];
        _aboveSubblockModes = new byte[_columns * BlockSize];
        // The caller's reserve covers two bytes for every padded pixel; the tokens take what the arrays above leave.
        _tokens = new ushort[Math.Min(MaximumBufferedTokens, _sourceY.Length / 8 * 7) + 2 * MaximumMacroblockTokens];
        _tokenWriter = new OfficeVp8BoolEncoder(Math.Min(4096, maximumPayloadBytes), maximumPayloadBytes, cancellationToken, memory);
    }

    internal static byte[] EncodeRgba32(byte[] rgba, int width, int height, bool hasAlpha, int quality,
        int maximumPayloadBytes, OfficeVp8EncodingMemory memory, CancellationToken cancellationToken,
        Action<OfficeRasterEncodingCheckpoint>? checkpointObserver) {
        var encoder = new OfficeVp8Encoder(rgba, width, height, hasAlpha, maximumPayloadBytes, memory, cancellationToken, checkpointObserver);
        byte[] payload = encoder.Encode(width, height, quality, maximumPayloadBytes, memory);
        encoder.Checkpoint();
        return payload;
    }

    private void Checkpoint() {
        _checkpointObserver?.Invoke(OfficeRasterEncodingCheckpoint.WebpCompressionBlock);
        _cancellationToken.ThrowIfCancellationRequested();
    }

    private byte[] Encode(int visibleWidth, int visibleHeight, int quality, int maximumPayloadBytes, OfficeVp8EncodingMemory memory) {
        int quantizerIndex = QualityToQuantizerIndex(quality);
        SetQuantizer(quantizerIndex);
        RefreshTokenCosts();
        for (int row = 0; row < _rows; row++) {
            Checkpoint();
            Array.Clear(_leftNonZero, 0, _leftNonZero.Length);
            Array.Clear(_leftSubblockModes, 0, _leftSubblockModes.Length);
            for (int column = 0; column < _columns; column++) {
                // Large images take a while, so cancellation is also seen inside a row.
                if ((column & 15) == 0) Checkpoint();
                EncodeMacroblock(column, row);
            }
            if (row + 1 < _rows) RefreshTokenCosts();
        }
        FlushTokens();
        byte[] tokens = PadToTwoBytes(_tokenWriter.Finish());

        var headerWriter = new OfficeVp8BoolEncoder(Math.Min(4096, maximumPayloadBytes),
            Math.Min(MaximumFirstPartitionBytes, maximumPayloadBytes), _cancellationToken, memory);
        WriteFrameHeader(headerWriter, quantizerIndex);
        WriteMacroblockHeaders(headerWriter);
        byte[] header = PadToTwoBytes(headerWriter.Finish());

        Checkpoint();
        int total = checked(FramePrefixLength + header.Length + tokens.Length);
        if (total > maximumPayloadBytes) throw new ArgumentException("VP8 output exceeds encoded-size limits.");
        memory.Reserve(total + 24L);
        var payload = new byte[total];
        WriteFramePrefix(payload, header.Length, visibleWidth, visibleHeight);
        Buffer.BlockCopy(header, 0, payload, FramePrefixLength, header.Length);
        Buffer.BlockCopy(tokens, 0, payload, FramePrefixLength + header.Length, tokens.Length);
        return payload;
    }
}
