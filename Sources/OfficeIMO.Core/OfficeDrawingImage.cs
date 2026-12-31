namespace OfficeIMO.Drawing;

/// <summary>
/// Positioned image element inside an <see cref="OfficeDrawing"/> canvas.
/// </summary>
public sealed class OfficeDrawingImage : OfficeDrawingElement {
    private readonly byte[]? _bytes;
    private readonly OfficeDeferredImageBytes? _deferred;

    /// <summary>
    /// Creates an image drawing element.
    /// </summary>
    /// <param name="bytes">Embedded source image bytes.</param>
    /// <param name="contentType">Optional content type (MIME type).</param>
    /// <param name="projection">Destination placement, crop, rotation, and flip settings.</param>
    /// <param name="options">
    /// Optional accessibility text, opacity and interpolation. <see cref="OfficeDrawingImageOptions.ClipPath"/> and
    /// <see cref="OfficeDrawingImageOptions.BehindContent"/> describe where <see cref="OfficeDrawing.AddImage"/> puts an image
    /// and must stay unset here.
    /// </param>
    public OfficeDrawingImage(byte[] bytes, string? contentType, OfficeImageProjection projection, OfficeDrawingImageOptions? options = null)
        : this(bytes, contentType, projection, options?.EffectiveAltText, options?.Opacity ?? 1D, options?.Interpolate ?? true,
            useDataSnapshot: false, options?.AltTextTitle, options?.Decorative ?? false) {
        if (options != null && (options.ClipPath != null || options.BehindContent)) {
            throw new ArgumentException("A standalone image element has no clip or layer; use OfficeDrawing.AddImage for those.", nameof(options));
        }
    }

    internal OfficeDrawingImage(byte[] bytes, string? contentType, OfficeImageProjection projection, string? altText, double opacity, bool interpolate, bool useDataSnapshot,
        string? altTextTitle = null, bool decorative = false) {
        ArgumentNullException.ThrowIfNull(bytes);

        if (bytes.Length == 0) {
            throw new ArgumentException("Image bytes cannot be empty.", nameof(bytes));
        }

        if (double.IsNaN(opacity) || double.IsInfinity(opacity) || opacity < 0D || opacity > 1D) {
            throw new ArgumentOutOfRangeException(nameof(opacity), "Image opacity must be between 0 and 1.");
        }

        _deferred = useDataSnapshot ? OfficeDeferredImageBytes.Find(bytes) : null;
        if (_deferred == null) _bytes = useDataSnapshot ? bytes : (byte[])bytes.Clone();
        ContentType = OfficeImageInfo.TryNormalizeImageContentType(contentType, out string normalizedContentType)
            ? normalizedContentType
            : OfficeImageInfo.NormalizeContentType(contentType);
        Projection = projection;
        AltText = decorative ? null : altText;
        AltTextTitle = altTextTitle;
        Decorative = decorative;
        Opacity = opacity;
        Interpolate = interpolate;
    }

    /// <summary>Embedded source image bytes.</summary>
    public byte[] Bytes => (byte[])EncodedBytes.Clone();

    /// <summary>Normalized content type (MIME type), when available.</summary>
    public string ContentType { get; }

    /// <summary>Destination placement, crop, rotation, and flip settings.</summary>
    public OfficeImageProjection Projection { get; }

    /// <summary>Text that describes the image for assistive technology, or null. Always null when <see cref="Decorative"/> is true.</summary>
    public string? AltText { get; }

    /// <summary>Optional short accessible title, separate from <see cref="AltText"/>.</summary>
    public string? AltTextTitle { get; }

    /// <summary>Whether the image is decorative, so adapters that tag content treat it as an artifact.</summary>
    public bool Decorative { get; }

    /// <summary>Element opacity from 0 transparent to 1 opaque.</summary>
    public double Opacity { get; }

    /// <summary>Whether renderers may smooth pixels while scaling the image.</summary>
    public bool Interpolate { get; }

    /// <summary>Whether the transparency of the pixels is a soft mask of the source, which leaves the whole frame covered.</summary>
    internal bool IsSoftMasked { get; set; }

    /// <summary>Whether the drawing shows the same bytes many times, so SVG stores them once.</summary>
    internal bool IsRepeated { get; set; }

    internal byte[] EncodedBytes => _bytes ?? _deferred!.GetBytes();

    /// <summary>Returns a copy at another projection that keeps the payload, accessibility text, opacity and interpolation.</summary>
    internal OfficeDrawingImage WithProjection(OfficeImageProjection projection) =>
        new OfficeDrawingImage(_bytes ?? _deferred!.Handle, ContentType, projection, AltText, Opacity, Interpolate, useDataSnapshot: true, AltTextTitle, Decorative) { IsSoftMasked = IsSoftMasked, IsRepeated = IsRepeated };

    internal OfficeDrawingImage WithOpacity(double opacity) =>
        new OfficeDrawingImage(_bytes ?? _deferred!.Handle, ContentType, Projection, AltText, opacity, Interpolate, useDataSnapshot: true, AltTextTitle, Decorative) { IsSoftMasked = IsSoftMasked, IsRepeated = IsRepeated };

    /// <summary>An opaque image in the same frame.</summary>
    internal OfficeDrawingImage CreateFrameCoverage() => new OfficeDrawingImage(OpaquePixel.Value, "image/png",
        new OfficeImageProjection(new OfficeImagePlacement(Projection.X, Projection.Y, Projection.Width, Projection.Height), default,
            Projection.RotationDegrees, Projection.RotationCenterX, Projection.RotationCenterY),
        null, 1D, interpolate: false, useDataSnapshot: true);

    private static readonly System.Lazy<byte[]> OpaquePixel = new System.Lazy<byte[]>(() =>
        OfficeRasterImageEncoder.Encode(new OfficeRasterImage(1, 1, OfficeColor.Black), OfficeImageExportFormat.Png));

    internal override OfficeDrawingElement CloneElement() => WithProjection(Projection);
}
