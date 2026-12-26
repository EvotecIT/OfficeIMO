using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed class ShapeBlock : IPdfBlock {
    public OfficeShape Shape { get; }
    public PdfDrawingStyle? Style { get; }
    /// <summary>Whether Start and End in the style, or in the page default when there is none, count from the right.</summary>
    public bool IsRightToLeft { get; set; }
    public string? LinkUri { get; }
    public string? LinkContents { get; }
    public OfficeAlignment Alignment => (Style ?? new PdfDrawingStyle()).Alignment;
    public double SpacingBefore => (Style ?? new PdfDrawingStyle()).SpacingBefore.ToPoints();
    public double SpacingAfter => (Style ?? new PdfDrawingStyle()).SpacingAfter.ToPoints();
    public string? AltText => Style?.AltText;
    public bool Decorative => Style?.Decorative == true;

    public ShapeBlock(OfficeShape shape, PdfDrawingStyle? style = null, string? linkUri = null, string? linkContents = null) {
        Guard.NotNull(shape, nameof(shape));
        Guard.OptionalUriAction(linkUri, nameof(linkUri));
        if (linkContents != null && linkUri == null) {
            throw new ArgumentException("Shape link contents require a link URI.", nameof(linkContents));
        }

        if (linkContents != null) {
            Guard.NotNullOrWhiteSpace(linkContents, nameof(linkContents));
        }

        Shape = shape.Clone();
        Style = style?.Clone();
        LinkUri = linkUri;
        LinkContents = linkUri == null ? null : linkContents ?? "Shape";
    }

    public ShapeBlock(OfficeShape shape, OfficeAlignment alignment, double spacingBefore, double spacingAfter, string? linkUri = null, string? linkContents = null)
        : this(shape, new PdfDrawingStyle {
            Alignment = alignment,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(spacingBefore),
            SpacingAfter = global::OfficeIMO.OfficeLength.Points(spacingAfter)
        }, linkUri, linkContents) {
    }
}
