namespace OfficeIMO.Drawing;

/// <summary>
/// Non-painting interactive link rectangle inside an <see cref="OfficeDrawing"/> scene.
/// Renderers that support interaction preserve it while raster renderers safely ignore it.
/// </summary>
public sealed class OfficeDrawingLink : OfficeDrawingElement {
    /// <summary>Creates a drawing link over a local rectangle.</summary>
    /// <param name="uri">Web, mail, telephone or local fragment target.</param>
    /// <param name="x">Left coordinate in drawing units.</param>
    /// <param name="y">Top coordinate in drawing units.</param>
    /// <param name="width">Interactive width in drawing units.</param>
    /// <param name="height">Interactive height in drawing units.</param>
    /// <param name="altText">Optional text that describes the link target for assistive technology.</param>
    /// <param name="altTextTitle">Optional short accessible title.</param>
    public OfficeDrawingLink(string uri, double x, double y, double width, double height, string? altText = null, string? altTextTitle = null) {
        if (!OfficeDrawingLinkPolicy.TryNormalize(uri, out string safeUri)) {
            throw new ArgumentException("Drawing link URI must be a safe web, mail, telephone, or local target.", nameof(uri));
        }
        ValidateFinite(x, nameof(x));
        ValidateFinite(y, nameof(y));
        ValidatePositive(width, nameof(width));
        ValidatePositive(height, nameof(height));
        Uri = safeUri;
        X = x;
        Y = y;
        Width = width;
        Height = height;
        AltText = string.IsNullOrWhiteSpace(altText) ? null : altText!.Trim();
        AltTextTitle = string.IsNullOrWhiteSpace(altTextTitle) ? null : altTextTitle!.Trim();
    }

    /// <summary>URI or local fragment target.</summary>
    public string Uri { get; }

    /// <summary>Left coordinate in drawing units.</summary>
    public double X { get; }

    /// <summary>Top coordinate in drawing units.</summary>
    public double Y { get; }

    /// <summary>Interactive width in drawing units.</summary>
    public double Width { get; }

    /// <summary>Interactive height in drawing units.</summary>
    public double Height { get; }

    /// <summary>Optional text that describes the link target for assistive technology.</summary>
    public string? AltText { get; }

    /// <summary>Optional short accessible title.</summary>
    public string? AltTextTitle { get; }

    internal override OfficeDrawingElement CloneElement() =>
        new OfficeDrawingLink(Uri, X, Y, Width, Height, AltText, AltTextTitle);

    private static void ValidateFinite(double value, string name) {
        if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(name);
    }

    private static void ValidatePositive(double value, string name) {
        ValidateFinite(value, name);
        if (value <= 0D) throw new ArgumentOutOfRangeException(name);
    }
}
