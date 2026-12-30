namespace OfficeIMO.Drawing;

/// <summary>What later blocks need to know about one 4x4 luma cell while the encoder tries choices.</summary>
internal struct OfficeAv1EncoderCell {
    internal byte LumaMode, ChromaMode, Skip, Width, Height, Transform;
    /// <summary>Level sum in the low six bits and the DC sign category above them.</summary>
    internal byte Luma, BlueChroma, RedChroma;
}

/// <summary>Neighbor state of the encoder's trials, addressed by position so that any region can be restored.</summary>
/// <remarks>Chroma state is stored in the even cell of each 8x8 luma square.</remarks>
internal sealed class OfficeAv1EncoderContext {
    internal const int CellBytes = 9;
    private readonly int _rows, _columns, _subsampling;
    private readonly OfficeAv1EncoderCell[] _cells;
    // Only the current superblock and the row above it are looked at, so rows are reused. Empty without palettes.
    private const int PaletteRows = 32;
    private readonly OfficeAv1PaletteCell[] _palettes;

    internal OfficeAv1EncoderContext(int miRows, int miCols, bool palettes, int subsampling = 1) {
        _subsampling = subsampling;
        _palettes = palettes ? new OfficeAv1PaletteCell[checked(PaletteRows * miCols)] : Array.Empty<OfficeAv1PaletteCell>();
        _rows = miRows;
        _columns = miCols;
        _cells = new OfficeAv1EncoderCell[checked(miRows * miCols)];
    }

    internal ref OfficeAv1EncoderCell Cell(int row, int col) => ref _cells[row * _columns + col];

    internal static long Bytes(int miRows, int miCols, bool palettes) => (long)miRows * miCols * CellBytes + (palettes ? 24L * PaletteRows * miCols : 0L);

    internal ref OfficeAv1PaletteCell PaletteCell(int row, int col) => ref _palettes[(row & (PaletteRows - 1)) * _columns + col];

    internal void SetPalettes(OfficeAv1BlockRegion region, OfficeAv1PaletteCell cell) {
        int endRow = Math.Min(_rows, region.MiRow + region.Height / 4), endCol = Math.Min(_columns, region.MiCol + region.Width / 4);
        for (int row = region.MiRow; row < endRow; row++)
            for (int col = region.MiCol; col < endCol; col++) PaletteCell(row, col) = cell;
    }

    internal int PartitionContext(OfficeAv1Tile tile, int row, int col, int units) =>
        (row > tile.MiRowStart && Cell(row - 1, col).Width < units ? 1 : 0) +
        (col > tile.MiColStart && Cell(row, col - 1).Height < units ? 2 : 0);

    internal int SkipContext(OfficeAv1Tile tile, int row, int col) =>
        (row > tile.MiRowStart ? Cell(row - 1, col).Skip : 0) + (col > tile.MiColStart ? Cell(row, col - 1).Skip : 0);

    internal int DepthContext(OfficeAv1Tile tile, int row, int col, int maximum) =>
        (row > tile.MiRowStart && OfficeAv1TransformSize.Width(Cell(row - 1, col).Transform) >= OfficeAv1TransformSize.Width(maximum) ? 1 : 0) +
        (col > tile.MiColStart && OfficeAv1TransformSize.Height(Cell(row, col - 1).Transform) >= OfficeAv1TransformSize.Height(maximum) ? 1 : 0);

    /// <summary>Contexts of the all-zero flag and the first sign of a transform.</summary>
    internal void Coefficients(OfficeAv1Tile tile, OfficeAv1BlockRegion region, OfficeAv1TransformBlock block, out int skipContext, out int signContext) {
        int plane = block.Plane, sub = plane == 0 ? 0 : _subsampling, sign = 0, aboveLevel = 0, leftLevel = 0, aboveAny = 0, leftAny = 0;
        int row = block.Y / 4 << sub, col = block.X / 4 << sub;
        if (row > tile.MiRowStart) {
            for (int i = 0; i < block.Width / 4 && col + (i << sub) < _columns; i++) {
                int value = Coefficient(row - 1 - sub, col + (i << sub), plane);
                aboveLevel = Math.Max(aboveLevel, value & 63);
                aboveAny |= value;
                sign += (value >> 6) == 1 ? -1 : (value >> 6) == 2 ? 1 : 0;
            }
        }
        if (col > tile.MiColStart) {
            for (int i = 0; i < block.Height / 4 && row + (i << sub) < _rows; i++) {
                int value = Coefficient(row + (i << sub), col - 1 - sub, plane);
                leftLevel = Math.Max(leftLevel, value & 63);
                leftAny |= value;
                sign += (value >> 6) == 1 ? -1 : (value >> 6) == 2 ? 1 : 0;
            }
        }
        signContext = sign < 0 ? 1 : sign > 0 ? 2 : 0;
        if (plane != 0) {
            skipContext = 7 + (aboveAny != 0 ? 1 : 0) + (leftAny != 0 ? 1 : 0) +
                (Math.Max(4, region.Width >> sub) * Math.Max(4, region.Height >> sub) > block.Width * block.Height ? 3 : 0);
        } else if (region.Width == block.Width && region.Height == block.Height) {
            skipContext = 0;
        } else {
            int largest = Math.Max(aboveLevel, leftLevel);
            skipContext = largest == 0 ? 1 : aboveLevel == 0 || leftLevel == 0 ? 2 + (largest > 3 ? 1 : 0)
                : largest <= 3 ? 4 : Math.Min(aboveLevel, leftLevel) <= 3 ? 5 : 6;
        }
    }

    internal void SetCoefficients(OfficeAv1TransformBlock block, int levelSum, int category) {
        int plane = block.Plane, sub = plane == 0 ? 0 : _subsampling, row = block.Y / 4 << sub, col = block.X / 4 << sub;
        byte value = (byte)(levelSum | category << 6);
        for (int r = 0; r < block.Height / 4 && row + (r << sub) < _rows; r++)
            for (int c = 0; c < block.Width / 4 && col + (c << sub) < _columns; c++) {
                ref OfficeAv1EncoderCell cell = ref Cell(row + (r << sub), col + (c << sub));
                if (plane == 0) cell.Luma = value;
                else if (plane == 1) cell.BlueChroma = value;
                else cell.RedChroma = value;
            }
    }

    private int Coefficient(int row, int col, int plane) {
        ref OfficeAv1EncoderCell cell = ref Cell(row, col);
        return plane == 0 ? cell.Luma : plane == 1 ? cell.BlueChroma : cell.RedChroma;
    }

    internal bool HasPalettes => _palettes.Length != 0;

    internal void Copy(OfficeAv1EncoderCell[] cells, OfficeAv1PaletteCell[] palettes, OfficeAv1BlockRegion region, bool save) {
        int width = Math.Min(region.Width / 4, _columns - region.MiCol), height = Math.Min(region.Height / 4, _rows - region.MiRow);
        for (int r = 0; r < height; r++) {
            int at = (region.MiRow + r) * _columns + region.MiCol;
            if (save) Array.Copy(_cells, at, cells, r * width, width);
            else Array.Copy(cells, r * width, _cells, at, width);
            if (_palettes.Length == 0) continue;
            at = ((region.MiRow + r) & (PaletteRows - 1)) * _columns + region.MiCol;
            if (save) Array.Copy(_palettes, at, palettes, r * width, width);
            else Array.Copy(palettes, r * width, _palettes, at, width);
        }
    }
}
