namespace OfficeIMO.Drawing;

/// <summary>
/// How <see cref="OfficeDrawing.AddImage(byte[], string?, OfficeImageProjection, OfficeDrawingImageOptions?)"/> places and
/// describes an image: accessibility text, opacity, scaling interpolation, an optional clip and whether it goes behind
/// existing content.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OfficeDrawingImageOptions {
    /// <summary>Text that describes the image for assistive technology. Ignored when <see cref="Decorative"/> is true.</summary>
    public string? AltText { get; set; }

    /// <summary>Short accessible title for the image, separate from <see cref="AltText"/>.</summary>
    public string? AltTextTitle { get; set; }

    /// <summary>Marks the image as decorative, so adapters that tag content treat it as an artifact without alternative text.</summary>
    public bool Decorative { get; set; }

    /// <summary>Image opacity from 0 (transparent) to 1 (opaque). Defaults to 1.</summary>
    public double Opacity { get; set; } = 1D;

    /// <summary>Whether renderers may smooth pixels while scaling the image. Defaults to true; false keeps hard pixel edges.</summary>
    public bool Interpolate { get; set; } = true;

    /// <summary>
    /// Optional clip path. Its origin sits at <see cref="ClipX"/>, <see cref="ClipY"/> in drawing units, and the clip must fit
    /// inside the drawing; the image itself may then extend past the drawing bounds. Null draws the image unclipped.
    /// </summary>
    public OfficeClipPath? ClipPath { get; set; }

    /// <summary>Horizontal position of <see cref="ClipPath"/> in drawing units.</summary>
    public double ClipX { get; set; }

    /// <summary>Vertical position of <see cref="ClipPath"/> in drawing units.</summary>
    public double ClipY { get; set; }

    /// <summary>
    /// Draws the image behind the drawing's existing foreground content, above an initial page background. Cannot be combined
    /// with <see cref="ClipPath"/>.
    /// </summary>
    public bool BehindContent { get; set; }

    internal string? EffectiveAltText => Decorative ? null : AltText;
}
