namespace OfficeIMO.Drawing;

/// <summary>One leaf's palette samples, padded index maps and optional filter-intra mode.</summary>
/// <remarks>Owned arrays are not exposed: publishing a cache cannot be altered by a caller's later writes.</remarks>
internal sealed class OfficeAv1Palette {
    private readonly ushort[] _y, _u, _v;
    private readonly byte[] _mapY, _mapUv;
    internal OfficeAv1Palette(ushort[] y, ushort[] u, ushort[] v, byte[] mapY, byte[] mapUv,
        int width, int height, int filterMode, int subX = 1, int subY = 1) {
        _y = y; _u = u; _v = v; _mapY = mapY; _mapUv = mapUv;
        Width = width; Height = height; FilterMode = filterMode;
        ChromaWidth = System.Math.Max(4, width >> subX); ChromaHeight = System.Math.Max(4, height >> subY);
    }
    internal int SizeY => _y.Length;
    internal int SizeUv => _u.Length;
    internal int Width { get; }
    internal int Height { get; }
    internal int ChromaWidth { get; }
    internal int ChromaHeight { get; }
    /// <summary>-1 means filter-intra is not selected; otherwise the AV1 mode is 0..4.</summary>
    internal int FilterMode { get; }
    internal ushort Color(int plane, int index) => (plane == 0 ? _y : plane == 1 ? _u : _v)[index];
    internal byte Index(bool chroma, int row, int col) =>
        (chroma ? _mapUv : _mapY)[row * (chroma ? ChromaWidth : Width) + col];
}
