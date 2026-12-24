namespace OfficeIMO.Pdf;

/// <summary>Expected size of an optimized PDF, worked out without changing the document.</summary>
public sealed class PdfOptimizationEstimate {
    internal PdfOptimizationEstimate(long originalLengthBytes, long estimatedLengthBytes, long minimumLengthBytes, long maximumLengthBytes,
        bool isExact, bool? targetSizeReached, PdfImageCompressionStep? images) {
        OriginalLengthBytes = originalLengthBytes;
        EstimatedLengthBytes = estimatedLengthBytes;
        MinimumLengthBytes = minimumLengthBytes;
        MaximumLengthBytes = maximumLengthBytes;
        IsExact = isExact;
        TargetSizeReached = targetSizeReached;
        ImageDpi = images?.Dpi;
        ImageJpegQuality = images?.JpegQuality;
    }

    /// <summary>Input PDF length in bytes.</summary>
    public long OriginalLengthBytes { get; }

    /// <summary>Expected length of the optimized PDF in bytes.</summary>
    public long EstimatedLengthBytes { get; }

    /// <summary>
    /// Low end of the expected range. It assumes every image that was not tried shrinks as well as the best one that was.
    /// Equal to <see cref="EstimatedLengthBytes"/> when <see cref="IsExact"/> is true.
    /// </summary>
    public long MinimumLengthBytes { get; }

    /// <summary>
    /// High end of the expected range. It assumes every image that was not tried shrinks as little as the worst one that was,
    /// so an image unlike the ones tried can still take the result outside the range.
    /// </summary>
    public long MaximumLengthBytes { get; }

    /// <summary>
    /// True when the whole optimization was carried out, so applying the same options returns exactly this length.
    /// Documents with more than a few images are estimated from a sample instead.
    /// </summary>
    public bool IsExact { get; }

    /// <summary>Whether the expected length fits the requested target size, or null when no target was set.</summary>
    public bool? TargetSizeReached { get; }

    /// <summary>Highest image resolution kept, in pixels per inch, or null when images keep their exact pixels.</summary>
    public int? ImageDpi { get; }

    /// <summary>JPEG quality used for images, from 1 through 100, or null when images keep their exact pixels.</summary>
    public int? ImageJpegQuality { get; }
}
