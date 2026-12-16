namespace OfficeIMO.Drawing;

/// <summary>How a DrawingML shape fill is painted.</summary>
public enum OfficeShapeFillKind {
    /// <summary>One color (<c>a:solidFill</c>).</summary>
    Solid,
    /// <summary>A linear gradient at an angle (<c>a:gradFill</c> with <c>a:lin</c>).</summary>
    LinearGradient,
    /// <summary>A gradient that spreads out from the center along a path (<c>a:gradFill</c> with <c>a:path</c>).</summary>
    PathGradient,
    /// <summary>A two-color preset pattern (<c>a:pattFill</c>).</summary>
    Pattern,
    /// <summary>An image stretched or tiled over the shape (<c>a:blipFill</c>).</summary>
    Picture,
    /// <summary>No fill; the shape interior stays transparent (<c>a:noFill</c>).</summary>
    None
}

/// <summary>The outline a path gradient follows from its center outward.</summary>
public enum OfficeGradientPathShape {
    /// <summary>Circles (<c>circle</c>), Office's radial gradient.</summary>
    Circle,
    /// <summary>Rectangles (<c>rect</c>).</summary>
    Rectangle,
    /// <summary>The shape's own outline (<c>shape</c>).</summary>
    Shape
}

/// <summary>
/// A DrawingML shape fill: a solid color, a linear or path gradient, a preset pattern, a picture or no fill.
/// Documents read and write it for shapes, text boxes and other drawings. <see cref="None"/> is an explicit empty fill;
/// a null fill leaves the choice to the shape's style.
/// </summary>
/// <remarks>
/// A color converts implicitly to a solid fill. Gradient stops keep their colors and positions from 0 to 1 in order;
/// a linear gradient's angle is measured clockwise from left-to-right, as Office measures it.
/// </remarks>
public sealed class OfficeShapeFill {
    private readonly byte[]? _imageBytes;

    private OfficeShapeFill(OfficeShapeFillKind kind, OfficeColor color, IReadOnlyList<OfficeGradientStop> stops, double angle,
        OfficeGradientPathShape path, OfficePresetPatternType pattern, OfficeColor background, byte[]? imageBytes, string? imageContentType,
        bool rotateWithShape = true, bool tile = false, double? opacity = null) {
        Kind = kind;
        Color = color;
        GradientStops = stops;
        GradientAngleDegrees = angle;
        GradientPath = path;
        Pattern = pattern;
        BackgroundColor = background;
        _imageBytes = imageBytes;
        ImageContentType = imageContentType;
        RotateWithShape = rotateWithShape;
        Tile = tile;
        Opacity = opacity;
    }

    /// <summary>Gets the explicit empty fill (<c>a:noFill</c>).</summary>
    public static OfficeShapeFill None { get; } =
        new(OfficeShapeFillKind.None, default, Array.Empty<OfficeGradientStop>(), 0D, OfficeGradientPathShape.Circle, default, default, null, null);

    /// <summary>Gets how the fill is painted.</summary>
    public OfficeShapeFillKind Kind { get; }

    /// <summary>Gets the solid color, or a pattern's foreground color. Default for gradients and pictures.</summary>
    public OfficeColor Color { get; }

    /// <summary>Gets a pattern's background color. Default for other fills.</summary>
    public OfficeColor BackgroundColor { get; }

    /// <summary>Gets the gradient stops in position order; empty for other fills.</summary>
    public IReadOnlyList<OfficeGradientStop> GradientStops { get; }

    /// <summary>Gets a linear gradient's clockwise angle in degrees, where 0 runs left to right and 90 top to bottom.</summary>
    public double GradientAngleDegrees { get; }

    /// <summary>Gets the outline a path gradient follows.</summary>
    public OfficeGradientPathShape GradientPath { get; }

    /// <summary>Gets the preset pattern of a pattern fill.</summary>
    public OfficePresetPatternType Pattern { get; }

    /// <summary>Gets a copy of a picture fill's image bytes, or null for other fills and pictures whose image is not stored in the document.</summary>
    public byte[]? ImageBytes => _imageBytes == null ? null : (byte[])_imageBytes.Clone();

    /// <summary>Gets the content type of a picture fill's image, such as <c>image/png</c>, when it is known.</summary>
    public string? ImageContentType { get; }

    /// <summary>Gets whether a gradient turns with the shape when the shape is rotated. True by default, as in DrawingML.</summary>
    public bool RotateWithShape { get; }

    /// <summary>Gets whether a picture fill repeats the image as tiles instead of stretching it over the shape.</summary>
    public bool Tile { get; }

    /// <summary>Gets a picture fill's opacity from 0 (transparent) to 1 (opaque), or null when the image is drawn as stored.</summary>
    public double? Opacity { get; }

    /// <summary>Creates a solid fill.</summary>
    public static OfficeShapeFill Solid(OfficeColor color) =>
        new(OfficeShapeFillKind.Solid, color, Array.Empty<OfficeGradientStop>(), 0D, OfficeGradientPathShape.Circle, default, default, null, null);

    /// <summary>Creates a linear gradient with evenly spaced colors.</summary>
    /// <param name="angleDegrees">Clockwise angle; 0 runs left to right and 90 top to bottom.</param>
    /// <param name="colors">Two or more colors, from the start of the gradient to its end.</param>
    public static OfficeShapeFill LinearGradient(double angleDegrees, params OfficeColor[] colors) =>
        LinearGradient(angleDegrees, EvenStops(colors));

    /// <summary>Creates a linear gradient from explicit stops.</summary>
    /// <param name="angleDegrees">Clockwise angle; 0 runs left to right and 90 top to bottom.</param>
    /// <param name="stops">Two or more stops; they are kept in position order.</param>
    /// <param name="rotateWithShape">Whether the gradient turns with the shape when the shape is rotated.</param>
    public static OfficeShapeFill LinearGradient(double angleDegrees, IEnumerable<OfficeGradientStop> stops, bool rotateWithShape = true) {
        if (double.IsNaN(angleDegrees) || double.IsInfinity(angleDegrees)) {
            throw new ArgumentOutOfRangeException(nameof(angleDegrees), "The gradient angle must be a finite number of degrees.");
        }
        double angle = angleDegrees % 360D;
        if (angle < 0D) angle += 360D;
        return new(OfficeShapeFillKind.LinearGradient, default, OrderStops(stops), angle, OfficeGradientPathShape.Circle, default, default, null, null,
            rotateWithShape);
    }

    /// <summary>Creates a gradient that spreads from the center outward; the first stop is at the center.</summary>
    /// <param name="path">The outline the gradient follows.</param>
    /// <param name="stops">Two or more stops; they are kept in position order.</param>
    /// <param name="rotateWithShape">Whether the gradient turns with the shape when the shape is rotated.</param>
    public static OfficeShapeFill PathGradient(OfficeGradientPathShape path, IEnumerable<OfficeGradientStop> stops, bool rotateWithShape = true) =>
        new(OfficeShapeFillKind.PathGradient, default, OrderStops(stops), 0D, path, default, default, null, null, rotateWithShape);

    /// <summary>Creates a two-color preset pattern fill.</summary>
    /// <param name="pattern">The preset pattern.</param>
    /// <param name="foreground">The color of the pattern's lines and dots.</param>
    /// <param name="background">The color behind them.</param>
    public static OfficeShapeFill Patterned(OfficePresetPatternType pattern, OfficeColor foreground, OfficeColor background) =>
        new(OfficeShapeFillKind.Pattern, foreground, Array.Empty<OfficeGradientStop>(), 0D, OfficeGradientPathShape.Circle, pattern, background, null, null);

    /// <summary>Creates a fill that stretches or tiles an image over the shape.</summary>
    /// <param name="imageBytes">The encoded image, such as PNG or JPEG.</param>
    /// <param name="contentType">The image content type; detected from the bytes when null.</param>
    /// <param name="tile">Whether the image repeats as tiles instead of stretching over the shape.</param>
    /// <param name="opacity">Opacity from 0 (transparent) to 1 (opaque); null draws the image as stored.</param>
    public static OfficeShapeFill Picture(byte[] imageBytes, string? contentType = null, bool tile = false, double? opacity = null) {
        if (imageBytes == null || imageBytes.Length == 0) throw new ArgumentException("Image bytes are required.", nameof(imageBytes));
        ValidateOpacity(opacity);
        return new(OfficeShapeFillKind.Picture, default, Array.Empty<OfficeGradientStop>(), 0D, OfficeGradientPathShape.Circle, default, default,
            (byte[])imageBytes.Clone(), string.IsNullOrWhiteSpace(contentType) ? null : contentType!.Trim(), tile: tile, opacity: opacity);
    }

    /// <summary>A picture fill read from a document; the bytes are owned by the fill and may be absent for a linked image.</summary>
    internal static OfficeShapeFill PictureFromDocument(byte[]? imageBytes, string? contentType, bool tile = false, double? opacity = null) {
        ValidateOpacity(opacity);
        return new(OfficeShapeFillKind.Picture, default, Array.Empty<OfficeGradientStop>(), 0D, OfficeGradientPathShape.Circle, default, default,
            imageBytes, contentType, tile: tile, opacity: opacity);
    }

    private static void ValidateOpacity(double? opacity) {
        if (opacity.HasValue && (double.IsNaN(opacity.Value) || opacity.Value < 0D || opacity.Value > 1D)) {
            throw new ArgumentOutOfRangeException(nameof(opacity), "Opacity must be between 0 and 1.");
        }
    }

    /// <summary>Converts a color to a solid fill.</summary>
    public static implicit operator OfficeShapeFill(OfficeColor color) => Solid(color);

    private static OfficeGradientStop[] EvenStops(OfficeColor[] colors) {
        if (colors == null || colors.Length < 2) throw new ArgumentException("A gradient needs at least two colors.", nameof(colors));
        var stops = new OfficeGradientStop[colors.Length];
        for (int index = 0; index < colors.Length; index++) {
            stops[index] = new OfficeGradientStop(index / (double)(colors.Length - 1), colors[index]);
        }
        return stops;
    }

    private static OfficeGradientStop[] OrderStops(IEnumerable<OfficeGradientStop> stops) {
        if (stops == null) throw new ArgumentNullException(nameof(stops));
        OfficeGradientStop[] ordered = stops.OrderBy(stop => stop.Offset).ToArray();
        if (ordered.Length < 2) throw new ArgumentException("A gradient needs at least two stops.", nameof(stops));
        return ordered;
    }
}
