namespace OfficeIMO.Drawing;

/// <summary>Trades encoding time for smaller files.</summary>
/// <remarks>Lossless formats decode to the same samples at every effort. AVIF keeps about the same quality.</remarks>
public enum OfficeImageEncodingEffort {
    /// <summary>Uses a single inexpensive compression plan.</summary>
    Fast,
    /// <summary>Uses bounded heuristics and one compression pass; the default for document image exports.</summary>
    Balanced,
    /// <summary>Searches competing filters and transform plans for smaller output.</summary>
    Smallest
}
