namespace OfficeIMO.Drawing;

/// <summary>JPEG decoding options used inside the raster pipeline; callers set these through <see cref="OfficeRasterDecodeOptions"/>.</summary>
internal readonly struct OfficeJpegDecodeOptions {
    /// <summary>
    /// Enables higher-quality chroma upsampling when components are subsampled.
    /// </summary>
    public bool HighQualityChroma { get; }

    /// <summary>
    /// Allows truncated DCT-based scan data (best-effort decode). Lossless scans require complete entropy data.
    /// </summary>
    public bool AllowTruncated { get; }

    /// <summary>Returns stored sample order without applying the JPEG's optional EXIF display orientation.</summary>
    public bool IgnoreExifOrientation { get; }

    /// <summary>Source pixels averaged into one decoded pixel along each axis: 1, 2, 4 or 8. Baseline frames only above 1.</summary>
    internal int Reduction => _reduction == 0 ? 1 : _reduction;

    private readonly int _reduction;

    /// <summary>
    /// Creates JPEG decode options.
    /// </summary>
    public OfficeJpegDecodeOptions(bool highQualityChroma = false, bool allowTruncated = false)
        : this(highQualityChroma, allowTruncated, ignoreExifOrientation: false) {
    }

    /// <summary>Creates JPEG decode options with an explicit EXIF orientation policy.</summary>
    public OfficeJpegDecodeOptions(bool highQualityChroma, bool allowTruncated, bool ignoreExifOrientation)
        : this(highQualityChroma, allowTruncated, ignoreExifOrientation, reduction: 1) {
    }

    internal OfficeJpegDecodeOptions(bool highQualityChroma, bool allowTruncated, bool ignoreExifOrientation, int reduction) {
        if (reduction is not (1 or 2 or 4 or 8)) throw new ArgumentOutOfRangeException(nameof(reduction));
        _reduction = reduction;
        HighQualityChroma = highQualityChroma;
        AllowTruncated = allowTruncated;
        IgnoreExifOrientation = ignoreExifOrientation;
    }
}
