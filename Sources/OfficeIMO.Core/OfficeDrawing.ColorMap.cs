namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>
    /// Copy of the drawing with every painted colour replaced by <paramref name="color"/> and every image by
    /// <paramref name="image"/>, which receives the encoded bytes and returns an encoded PNG, or null to keep the image.
    /// </summary>
    internal OfficeDrawing MapColors(Func<OfficeColor, OfficeColor> color, Func<byte[], byte[]?> image) {
        OfficeDrawing copy = Clone();
        copy.ApplyColorTint(new PaintTint(color, image));
        return copy;
    }

    private static OfficeDrawingElement? MapImage(OfficeDrawingElement element, Func<byte[], byte[]?> map) => element switch {
        OfficeDrawingImage image when map(image.EncodedBytes) is { } bytes => new OfficeDrawingImage(bytes, "image/png", image.Projection,
            image.AltText, image.Opacity, image.Interpolate, useDataSnapshot: true, image.AltTextTitle, image.Decorative),
        OfficeDrawingImagePattern pattern when map(pattern.EncodedBytes) is { } bytes => pattern.WithImage(bytes, "image/png"),
        _ => null
    };
}
