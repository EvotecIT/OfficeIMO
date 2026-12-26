namespace OfficeIMO.Drawing;

/// <summary>
/// Clipped repeating image pattern inside an <see cref="OfficeDrawing" /> canvas.
/// </summary>
public sealed class OfficeDrawingImagePattern : OfficeDrawingElement {
    private readonly byte[] _bytes;

    /// <summary>Creates a bounded image-pattern element.</summary>
    public OfficeDrawingImagePattern(
        byte[] bytes,
        string? contentType,
        OfficeImagePatternLayout layout,
        int maxTileCount = 16384,
        double opacity = 1D) {
        ArgumentNullException.ThrowIfNull(bytes);
        if (bytes.Length == 0) throw new ArgumentException("Image-pattern bytes cannot be empty.", nameof(bytes));
        if (maxTileCount <= 0) throw new ArgumentOutOfRangeException(nameof(maxTileCount), "Maximum image-pattern tile count must be positive.");
        if (layout.EstimatedTileCount > maxTileCount) throw new OfficeLimitExceededException(OfficeLimitOwners.Office, nameof(maxTileCount), maxTileCount, message: "Image pattern exceeds the configured tile-count limit.");
        if (double.IsNaN(opacity) || double.IsInfinity(opacity) || opacity < 0D || opacity > 1D) {
            throw new ArgumentOutOfRangeException(nameof(opacity), "Image-pattern opacity must be between 0 and 1.");
        }

        _bytes = (byte[])bytes.Clone();
        ContentType = OfficeImageInfo.TryNormalizeImageContentType(contentType, out string normalizedContentType)
            ? normalizedContentType
            : OfficeImageInfo.NormalizeContentType(contentType);
        Layout = layout;
        MaxTileCount = maxTileCount;
        Opacity = opacity;
    }

    internal OfficeDrawingImagePattern(
        byte[] bytes,
        string contentType,
        OfficeImagePatternLayout layout,
        int maxTileCount,
        double opacity,
        bool useSnapshot) {
        _bytes = useSnapshot ? bytes : (byte[])bytes.Clone();
        ContentType = contentType;
        Layout = layout;
        MaxTileCount = maxTileCount;
        Opacity = opacity;
    }

    /// <summary>Detached encoded source-image bytes.</summary>
    public byte[] Bytes => (byte[])_bytes.Clone();

    /// <summary>Normalized image media type, when available.</summary>
    public string ContentType { get; }

    /// <summary>Pattern area, origin tile, and repeat axes.</summary>
    public OfficeImagePatternLayout Layout { get; }

    /// <summary>Maximum tile count accepted by expansion-based backends.</summary>
    public int MaxTileCount { get; }

    /// <summary>Element opacity from 0 transparent to 1 opaque.</summary>
    public double Opacity { get; }

    internal byte[] EncodedBytes => _bytes;

    internal OfficeDrawingImagePattern WithOpacity(double opacity) =>
        new OfficeDrawingImagePattern(_bytes, ContentType, Layout, MaxTileCount, opacity, useSnapshot: true);

    internal OfficeDrawingImagePattern WithImage(byte[] bytes, string contentType) =>
        new OfficeDrawingImagePattern(bytes, contentType, Layout, MaxTileCount, Opacity, useSnapshot: true);

    internal override OfficeDrawingElement CloneElement() => WithOpacity(Opacity);
}
