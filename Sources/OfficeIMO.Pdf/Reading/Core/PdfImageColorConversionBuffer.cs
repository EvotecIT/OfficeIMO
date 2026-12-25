namespace OfficeIMO.Pdf;

/// <summary>Owns reusable component buffers for one image color-conversion chain.</summary>
internal sealed class PdfImageColorConversionBuffer {
    internal PdfImageColorConversionBuffer(
        int componentCount,
        PdfImageColorConversionBuffer? alternate) {
        Components = new double[componentCount];
        Alternate = alternate;
    }

    internal double[] Components { get; }

    internal PdfImageColorConversionBuffer? Alternate { get; }

    private const int RecentColorBits = 10;
    private ulong[]? _recentSamples; // sample bytes, with the bit above them set once an entry is in use
    private OfficeColor[]? _recentColors;
    private object? _recentTransform;

    /// <summary>
    /// Finds the entry of a pixel with up to four sample bytes among recently converted ones. The same samples and decode
    /// transform always give the same color, and neighbouring pixels often repeat.
    /// </summary>
    internal bool TryGetRecent(uint samples, object? transform, out int entry, out OfficeColor color) {
        entry = (int)((samples * 0x9E3779B1U) >> (32 - RecentColorBits));
        if (_recentSamples == null || !ReferenceEquals(_recentTransform, transform)) {
            _recentSamples = new ulong[1 << RecentColorBits];
            _recentColors = new OfficeColor[1 << RecentColorBits];
            _recentTransform = transform;
        }
        color = _recentColors![entry];
        return _recentSamples[entry] == (InUse | samples);
    }

    internal void SetRecent(int entry, uint samples, OfficeColor color) {
        _recentSamples![entry] = InUse | samples;
        _recentColors![entry] = color;
    }

    private const ulong InUse = 1UL << 32;
}
