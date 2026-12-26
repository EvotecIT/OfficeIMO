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

    private const int InitialRecentBits = 10, LargestRecentBits = 16;
    private int _recentBits = InitialRecentBits;
    private int _conversions;
    private ulong[]? _recentSamples; // sample bytes, with the bit above them set once an entry is in use
    private OfficeColor[]? _recentColors;
    private object? _recentTransform;

    /// <summary>
    /// Finds the color of a pixel with up to four sample bytes among recently converted ones. The same samples and decode
    /// transform always give the same color, and neighbouring pixels often repeat.
    /// </summary>
    internal bool TryGetRecent(uint samples, object? transform, out OfficeColor color) {
        if (_recentSamples == null || !ReferenceEquals(_recentTransform, transform)) {
            ClearRecent();
            _recentTransform = transform;
        }
        int entry = GetEntry(samples);
        color = _recentColors![entry];
        return _recentSamples![entry] == (InUse | samples);
    }

    internal void SetRecent(uint samples, OfficeColor color) {
        // A photo has far more colors than a drawing; one that keeps missing gets room for them.
        if (_recentBits < LargestRecentBits && ++_conversions > 1 << (InitialRecentBits + 2)) {
            _recentBits = LargestRecentBits;
            ClearRecent();
        }
        int entry = GetEntry(samples);
        _recentSamples![entry] = InUse | samples;
        _recentColors![entry] = color;
    }

    private void ClearRecent() {
        _recentSamples = new ulong[1 << _recentBits];
        _recentColors = new OfficeColor[1 << _recentBits];
    }

    private int GetEntry(uint samples) => (int)((samples * 0x9E3779B1U) >> (32 - _recentBits));

    private const ulong InUse = 1UL << 32;
}
