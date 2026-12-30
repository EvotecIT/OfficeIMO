namespace OfficeIMO.Drawing;

/// <summary>Trial reconstruction for the encoder, on the planes and with the edge rules that decoding uses.</summary>
/// <remarks>
/// The encoder tries choices for one superblock, then the tile reader replays the selected ones through the ordinary
/// consumer callbacks. The replay writes the final samples, so a trial never has to be exact about anything but them.
/// </remarks>
internal sealed partial class OfficeAv1FrameReconstructor {
    internal static OfficeAv1FrameReconstructor CreateForEncoding(OfficeAv1StillSequence sequence, OfficeAv1StillFrame frame,
        OfficeRasterDecodeOptions options) =>
        new OfficeAv1FrameReconstructor(Array.Empty<byte>(), sequence, frame, options, OfficeAv1ReconstructionStage.Unfiltered);

    internal ushort[][] Planes => _pixels;
    internal int Stride => _stride;
    internal OfficeAv1IntraPredictor Predictor => _predictor;

    /// <summary>Puts exact samples in place, which the replay then writes again.</summary>
    internal void FillPlanes(byte[][] source) {
        for (int plane = 0; plane < source.Length; plane++) {
            byte[] from = source[plane];
            ushort[] to = _pixels[plane];
            for (int i = 0; i < from.Length; i++) to[i] = from[i];
        }
    }

    internal void EncodeTile(OfficeAv1Tile tile, OfficeAv1TileReader reader, OfficeAv1SymbolReader symbols) {
        _tile = tile;
        _tileComplete = false;
        _sbRow = _sbCol = -1;
        reader.Read(symbols, this);
        if (!_tileComplete) throw new InvalidOperationException("The AV1 tile did not complete.");
    }

    internal void BeginTrials(int miRow, int miCol) {
        _sbRow = miRow;
        _sbCol = miCol;
        ResetDecoded();
    }

    /// <summary>Lets the replay start the superblock from clean availability.</summary>
    internal void EndTrials() => _sbRow = _sbCol = -1;

    /// <summary>Selects the leaf whose edges are used and forgets earlier trials inside a region.</summary>
    internal void BeginTrialBlock(OfficeAv1BlockRegion region) =>
        _block = new OfficeAv1TileBlock(region, default, default, default, null!, null!);

    internal void ForgetTrials(int plane, int x, int y, int width, int height) {
        int sub = _frame.SubX(plane);
        int column = (x - (_sbCol * 4 >> sub)) / 4, row = (y - (_sbRow * 4 >> sub)) / 4;
        for (int r = 0; r < height / 4; r++) Array.Clear(_decoded[plane], (row + r + 1) * 34 + column + 1, width / 4);
    }

    internal void SetTrialModes(OfficeAv1BlockRegion region, int luma, int chroma) {
        int endRow = Math.Min(_tile.MiRowEnd, region.MiRow + region.Height / 4);
        int endCol = Math.Min(_tile.MiColEnd, region.MiCol + region.Width / 4);
        for (int r = region.MiRow; r < endRow; r++)
            for (int c = region.MiCol; c < endCol; c++) {
                _yModes[r * _frame.MiCols + c] = (byte)luma;
                _uvModes[r * _frame.MiCols + c] = (byte)chroma;
            }
    }

    internal OfficeAv1PredictionEdges TrialEdges(OfficeAv1TransformBlock block) => Edges(block);
    internal bool TrialSmoothNeighbors(int plane) => SmoothNeighbors(plane);
    internal void MarkTrial(OfficeAv1TransformBlock block) => MarkDecoded(block);
}
