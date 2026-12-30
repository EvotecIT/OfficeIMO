namespace OfficeIMO.Pdf;

/// <summary>Controls the files and resource limits of a PDF asset extraction.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfAssetExtractionOptions {
    /// <summary>Exports supported image soft masks as straight-alpha, 32-bit RGBA PNGs. When false, uses ordinary image extraction. Default: true.</summary>
    public bool CompositeSoftMasks { get; set; } = true;

    /// <summary>Maximum number of source pages. Default: 10,000.</summary>
    public int MaxPages { get; set; } = 10_000;

    /// <summary>Maximum aggregate uncompressed output file bytes, including reports. Default: 512 MiB.</summary>
    public long MaxOutputBytes { get; set; } = 512L * 1024L * 1024L;

    /// <summary>Maximum aggregate work units for walking resource graphs and collecting image placements. Default: 16,000,000.</summary>
    public int MaxInspectionWork { get; set; } = 16_000_000;

    internal void Validate() {
        if (MaxPages <= 0) throw new ArgumentOutOfRangeException(nameof(MaxPages));
        if (MaxOutputBytes <= 0) throw new ArgumentOutOfRangeException(nameof(MaxOutputBytes));
        if (MaxInspectionWork <= 0) throw new ArgumentOutOfRangeException(nameof(MaxInspectionWork));
    }
}
