namespace OfficeIMO.Drawing;

public sealed partial class OfficeRasterImage {
    /// <summary>Returns a resized copy of the image.</summary>
    /// <remarks>
    /// Pass zero for one dimension to keep the aspect ratio. <see cref="OfficeRasterResizeOptions.Fit"/> decides how the image fills
    /// the requested size: <see cref="OfficeImageFit.Stretch"/> (the default) returns exactly that size, <see cref="OfficeImageFit.Contain"/>
    /// fits inside it without padding, and <see cref="OfficeImageFit.Cover"/> fills it and crops the overflow evenly. Working memory is
    /// checked before pixels are allocated.
    /// </remarks>
    /// <param name="width">Target width in pixels, or zero to follow the height.</param>
    /// <param name="height">Target height in pixels, or zero to follow the width.</param>
    /// <param name="options">Fit, sampling filter and filtering color space.</param>
    /// <param name="cancellationToken">Cancels planning and filtering.</param>
    public OfficeRasterImage Resize(int width, int height, OfficeRasterResizeOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeRasterResizeOptions plan = OfficeRasterResizeOptions.ForSize(Width, Height, width, height, options);
        return WithMetadata(OfficeRasterResampler.Resize(this, plan, cancellationToken));
    }

    /// <summary>Returns the pixels inside a rectangle that lies within the image.</summary>
    /// <param name="x">Left edge in pixels.</param>
    /// <param name="y">Top edge in pixels.</param>
    /// <param name="width">Width in pixels.</param>
    /// <param name="height">Height in pixels.</param>
    /// <param name="cancellationToken">Cancels copying.</param>
    public OfficeRasterImage Crop(int x, int y, int width, int height, CancellationToken cancellationToken = default) =>
        WithMetadata(OfficeRasterTransforms.Crop(this, x, y, width, height, cancellationToken));

    /// <summary>Returns the image rotated clockwise, with the canvas enlarged to keep every pixel.</summary>
    /// <remarks>Quarter turns move pixels exactly; other angles resample and fill uncovered corners with <paramref name="background"/>.</remarks>
    /// <param name="degrees">Clockwise angle in degrees.</param>
    /// <param name="background">Fill for uncovered corners; white when null.</param>
    /// <param name="cancellationToken">Cancels the rotation.</param>
    public OfficeRasterImage Rotate(double degrees, OfficeColor? background = null, CancellationToken cancellationToken = default) {
        OfficeRasterImage source = degrees % 90D == 0D ? this : MatchBackground(background, cancellationToken);
        return source.WithMetadata(OfficeRasterTransforms.Rotate(source, degrees, background, cancellationToken));
    }

    /// <summary>Returns the image mirrored horizontally, vertically, or both.</summary>
    /// <param name="horizontal">Mirrors left to right.</param>
    /// <param name="vertical">Mirrors top to bottom.</param>
    /// <param name="cancellationToken">Cancels copying.</param>
    public OfficeRasterImage Flip(bool horizontal, bool vertical, CancellationToken cancellationToken = default) =>
        WithMetadata(OfficeRasterTransforms.Flip(this, horizontal, vertical, cancellationToken));

    /// <summary>Returns the image skewed along each axis, with the canvas enlarged to keep every pixel.</summary>
    /// <param name="degreesX">Horizontal skew angle in degrees.</param>
    /// <param name="degreesY">Vertical skew angle in degrees.</param>
    /// <param name="background">Fill for uncovered areas; white when null.</param>
    /// <param name="cancellationToken">Cancels the transform.</param>
    public OfficeRasterImage Skew(double degreesX, double degreesY, OfficeColor? background = null, CancellationToken cancellationToken = default) {
        OfficeRasterImage source = MatchBackground(background, cancellationToken);
        return source.WithMetadata(OfficeRasterTransforms.Skew(source, degreesX, degreesY, background, cancellationToken));
    }

    /// <summary>Returns the image mapped through an affine transform onto a canvas of the given size.</summary>
    /// <remarks>Coordinates describe pixel edges. Sampling uses premultiplied alpha.</remarks>
    /// <param name="sourceToDestination">Transform from this image's pixel space to the result's.</param>
    /// <param name="width">Result width in pixels.</param>
    /// <param name="height">Result height in pixels.</param>
    /// <param name="background">Fill for pixels the source does not cover; white when null.</param>
    /// <param name="cancellationToken">Cancels the transform.</param>
    public OfficeRasterImage Transform(OfficeTransform sourceToDestination, int width, int height, OfficeColor? background = null,
        CancellationToken cancellationToken = default) {
        OfficeRasterImage source = MatchBackground(background, cancellationToken);
        return source.WithMetadata(OfficeRasterResampler.Transform(source, sourceToDestination, width, height, background, cancellationToken));
    }

    /// <summary>Returns the image turned and mirrored as an EXIF orientation describes.</summary>
    /// <param name="orientation">Orientation of the stored pixels.</param>
    /// <param name="cancellationToken">Cancels copying.</param>
    public OfficeRasterImage Orient(OfficeImageOrientation orientation, CancellationToken cancellationToken = default) {
        OfficeRasterImage result = WithMetadata(OfficeRasterTransforms.AutoOrient(this, (int)orientation, cancellationToken));
        if (orientation != OfficeImageOrientation.Normal) result.Metadata?.RemoveExifValue(OfficeExifTag.Orientation);
        return result;
    }

    /// <summary>Returns the image turned upright using the orientation recorded when it was loaded.</summary>
    /// <remarks>
    /// Loading already applies the EXIF orientation unless <see cref="OfficeRasterDecodeOptions.ApplyExifOrientation"/> is false, so this
    /// returns an unchanged copy when the pixels are already upright or the image was not loaded from a file.
    /// </remarks>
    /// <param name="cancellationToken">Cancels copying.</param>
    public OfficeRasterImage AutoOrient(CancellationToken cancellationToken = default) {
        OfficeImageOrientation orientation = DecodeInfo is { OrientationNormalized: false } info ? info.SourceOrientation : OfficeImageOrientation.Normal;
        return Orient(orientation, cancellationToken);
    }

    /// <summary>Returns the image with everything outside an antialiased ellipse made transparent.</summary>
    /// <param name="x">Left edge of the ellipse bounds in pixels.</param>
    /// <param name="y">Top edge of the ellipse bounds in pixels.</param>
    /// <param name="width">Ellipse width in pixels.</param>
    /// <param name="height">Ellipse height in pixels.</param>
    /// <param name="cancellationToken">Cancels masking.</param>
    public OfficeRasterImage MaskEllipse(double x, double y, double width, double height, CancellationToken cancellationToken = default) =>
        WithMetadata(OfficeRasterTransforms.MaskEllipse(this, x, y, width, height, cancellationToken));

    /// <summary>Returns the image with everything outside an antialiased polygon made transparent.</summary>
    /// <param name="points">Three or more vertices in pixels.</param>
    /// <param name="cancellationToken">Cancels masking.</param>
    public OfficeRasterImage MaskPolygon(IReadOnlyList<OfficePoint> points, CancellationToken cancellationToken = default) =>
        WithMetadata(OfficeRasterTransforms.MaskPolygon(this, points, cancellationToken));

    /// <summary>Returns the image with its corners rounded to the given radius and made transparent outside it.</summary>
    /// <param name="radius">Corner radius in pixels, limited to half the shorter side.</param>
    /// <param name="cancellationToken">Cancels masking.</param>
    public OfficeRasterImage MaskRoundedRectangle(double radius, CancellationToken cancellationToken = default) =>
        WithMetadata(OfficeRasterTransforms.MaskRoundedRectangle(this, radius, cancellationToken));

    /// <summary>Returns the image with a filter applied.</summary>
    /// <param name="filter">Filter created with the <see cref="OfficeRasterFilter"/> methods.</param>
    /// <param name="cancellationToken">Cancels filtering.</param>
    public OfficeRasterImage Apply(OfficeRasterFilter filter, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(filter);
        // A filter can add color, which a gray profile cannot describe.
        OfficeRasterImage source = OfficeIccPixelConverter.HasColorSpace(Metadata?.IccProfileData, "GRAY") ? ToSrgb(cancellationToken) : this;
        return source.WithMetadata(filter.Apply(source, cancellationToken));
    }

    /// <summary>Draws text, with any shadow and outline the options ask for, onto this image.</summary>
    /// <remarks>
    /// This image is changed. The rectangle places the measured text and gives its wrap width when wrapping is on; its height
    /// does not drop lines, and glyphs are cut at its edges only when <see cref="OfficeRasterTextOptions.Clip"/> is on.
    /// Cancellation can leave text partly drawn. Colors other than black and white are sRGB, so an image with another color profile is converted to sRGB first.
    /// </remarks>
    /// <param name="text">Text to draw.</param>
    /// <param name="x">Left edge of the text rectangle in pixels.</param>
    /// <param name="y">Top edge of the text rectangle in pixels.</param>
    /// <param name="width">Rectangle width in pixels.</param>
    /// <param name="height">Rectangle height in pixels.</param>
    /// <param name="color">Text color.</param>
    /// <param name="options">Font, layout and effects; 16-pixel default font when null.</param>
    /// <param name="cancellationToken">Cancels layout and drawing.</param>
    public void DrawText(string? text, double x, double y, double width, double height, OfficeColor color,
        OfficeRasterTextOptions? options = null, CancellationToken cancellationToken = default) {
        options ??= new OfficeRasterTextOptions();
        if (!string.IsNullOrEmpty(text)) {
            // A rejected call leaves the picture as it is.
            OfficeRasterText.Validate(this, x, y, width, height, options);
            MatchColors(color, cancellationToken);
            if (options.ShadowColor is { } shadow) MatchColors(shadow, cancellationToken);
            if (options.OutlineColor is { } outline) MatchColors(outline, cancellationToken);
        }
        OfficeRasterText.Draw(this, text, x, y, width, height, color, options, cancellationToken);
    }

    /// <summary>Draws another image, scaled into a rectangle, onto this image.</summary>
    /// <remarks>
    /// This image is changed; whatever falls outside it is cut off. An image can be drawn onto itself. Cancellation can leave
    /// the image partly drawn. When the two images have different color profiles, this image and what is drawn are converted to sRGB.
    /// Colors given to the other drawing methods are sRGB: unless the color is black or white, an image with another color profile is converted to sRGB first.
    /// </remarks>
    /// <param name="image">Image to draw.</param>
    /// <param name="x">Left edge of the rectangle in pixels.</param>
    /// <param name="y">Top edge of the rectangle in pixels.</param>
    /// <param name="width">Rectangle width in pixels; nothing is drawn when zero.</param>
    /// <param name="height">Rectangle height in pixels; nothing is drawn when zero.</param>
    /// <param name="opacity">Opacity from 0 to 1.</param>
    /// <param name="cancellationToken">Cancels drawing.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public void DrawImage(OfficeRasterImage image, double x, double y, double width, double height, double opacity = 1D,
        CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(image);
        RequireFinite(x, nameof(x));
        RequireFinite(y, nameof(y));
        RequireSize(width, nameof(width));
        RequireSize(height, nameof(height));
        DrawImage(image, new OfficeTransform(width / image.Width, 0D, 0D, height / image.Height, x, y), opacity, cancellationToken);
    }

    /// <summary>Draws another image through a transform, such as a move, a scale or a rotation, onto this image.</summary>
    /// <param name="image">Image to draw.</param>
    /// <param name="transform">Maps pixels of <paramref name="image"/> to pixels of this image.</param>
    /// <param name="opacity">Opacity from 0 to 1.</param>
    /// <param name="cancellationToken">Cancels drawing.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public void DrawImage(OfficeRasterImage image, OfficeTransform transform, double opacity = 1D, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        ArgumentNullException.ThrowIfNull(image);
        if (opacity is > 0D and <= 1D && transform.TryInvert(out _)) image = MatchColors(image, cancellationToken);
        CreateCanvas(cancellationToken).DrawAffineImage(image, transform, opacity);
    }

    /// <summary>Draws a line onto this image.</summary>
    /// <param name="x1">Horizontal start in pixels.</param>
    /// <param name="y1">Vertical start in pixels.</param>
    /// <param name="x2">Horizontal end in pixels.</param>
    /// <param name="y2">Vertical end in pixels.</param>
    /// <param name="color">Line color.</param>
    /// <param name="thickness">Line thickness in pixels.</param>
    /// <param name="cancellationToken">Cancels drawing.</param>
    public void DrawLine(double x1, double y1, double x2, double y2, OfficeColor color, double thickness = 1D,
        CancellationToken cancellationToken = default) {
        RequireFinite(x1, nameof(x1));
        RequireFinite(y1, nameof(y1));
        RequireFinite(x2, nameof(x2));
        RequireFinite(y2, nameof(y2));
        RequireSize(thickness, nameof(thickness));
        MatchColors(color, cancellationToken);
        CreateCanvas(cancellationToken).DrawLine(x1, y1, x2, y2, color, thickness);
    }

    /// <summary>Draws the closed outline of a polygon onto this image.</summary>
    /// <param name="points">Corners in pixels; two points give a line.</param>
    /// <param name="color">Outline color.</param>
    /// <param name="thickness">Outline thickness in pixels.</param>
    /// <param name="cancellationToken">Cancels drawing.</param>
    public void DrawPolygon(IReadOnlyList<OfficePoint> points, OfficeColor color, double thickness = 1D, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(points);
        RequireSize(thickness, nameof(thickness));
        for (int i = 0; i < points.Count; i++) {
            RequireFinite(points[i].X, nameof(points));
            RequireFinite(points[i].Y, nameof(points));
        }
        MatchColors(color, cancellationToken);
        CreateCanvas(cancellationToken).DrawPolygon(points, color, thickness);
    }

    /// <summary>Fills a rectangle on this image; a translucent color blends with the pixels below it.</summary>
    /// <param name="x">Left edge in pixels.</param>
    /// <param name="y">Top edge in pixels.</param>
    /// <param name="width">Width in pixels; nothing is drawn when zero.</param>
    /// <param name="height">Height in pixels; nothing is drawn when zero.</param>
    /// <param name="color">Fill color.</param>
    /// <param name="cancellationToken">Cancels drawing.</param>
    public void FillRectangle(double x, double y, double width, double height, OfficeColor color, CancellationToken cancellationToken = default) {
        RequireFinite(x, nameof(x));
        RequireFinite(y, nameof(y));
        RequireSize(width, nameof(width));
        RequireSize(height, nameof(height));
        if (width > 0D && height > 0D) MatchColors(color, cancellationToken);
        CreateCanvas(cancellationToken).FillRectangle(x, y, width, height, color);
    }

    private OfficeRasterCanvas CreateCanvas(CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        return new OfficeRasterCanvas(this, font: null, fonts: null, cancellationToken: cancellationToken);
    }

    private static void RequireFinite(double value, string name) {
        if (double.IsNaN(value) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(name, value, "The value must be a finite number.");
    }

    private static void RequireSize(double value, string name) {
        if (!(value >= 0D) || double.IsInfinity(value)) throw new ArgumentOutOfRangeException(name, value, "The value must be a finite number that is not negative.");
    }

    /// <summary>Measures text with the same fonts and layout <see cref="DrawText"/> uses.</summary>
    /// <param name="text">Text to measure.</param>
    /// <param name="options">Font and layout; 16-pixel default font when null.</param>
    /// <param name="wrapWidth">Wrap width in pixels, required when <see cref="OfficeRasterTextOptions.Wrap"/> is on.</param>
    /// <param name="cancellationToken">Cancels measurement.</param>
    public static OfficeTextBlockLayout MeasureText(string? text, OfficeRasterTextOptions? options = null, double? wrapWidth = null,
        CancellationToken cancellationToken = default) =>
        OfficeRasterText.Measure(text, options ?? new OfficeRasterTextOptions(), wrapWidth, cancellationToken);

    /// <summary>Gives a processed copy of this image its own copy of the metadata, and the depth of the source.</summary>
    internal OfficeRasterImage WithMetadata(OfficeRasterImage result) {
        result.SourceBits = SourceBits;
        if (Metadata != null && !ReferenceEquals(result, this)) result.Metadata = Metadata.Clone();
        return result;
    }
}
