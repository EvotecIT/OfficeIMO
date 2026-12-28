namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>
    /// Copy of the drawing with every painted colour replaced by <paramref name="color"/> and every image by
    /// <paramref name="image"/>, which receives the encoded bytes and returns an encoded picture, or null to keep the image.
    /// </summary>
    internal OfficeDrawing MapColors(Func<OfficeColor, OfficeColor> color, Func<byte[], byte[]?> image) {
        OfficeDrawing copy = Clone();
        copy.ApplyColorTint(new PaintTint(color, image));
        return copy;
    }

    private static OfficeDrawingElement? MapImage(OfficeDrawingElement element, Func<byte[], byte[]?> map) => element switch {
        OfficeDrawingImage image when map(image.EncodedBytes) is { } bytes => new OfficeDrawingImage(bytes, ContentTypeOf(bytes), image.Projection,
            image.AltText, image.Opacity, image.Interpolate, useDataSnapshot: true, image.AltTextTitle, image.Decorative),
        OfficeDrawingImagePattern pattern when map(pattern.EncodedBytes) is { } bytes => pattern.WithImage(bytes, ContentTypeOf(bytes)),
        _ => null
    };

    private static string ContentTypeOf(byte[] image) =>
        OfficeImageReader.TryIdentifyByContent(image, null, out OfficeImageInfo info) && info.ContentType is { Length: > 0 } type ? type : "image/png";
}
