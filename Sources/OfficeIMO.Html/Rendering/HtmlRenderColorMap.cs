using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Replaces every colour of finished paint and keeps text, vectors and structure as they are.</summary>
internal sealed class HtmlRenderColorMap {
    private readonly Func<OfficeColor, OfficeColor> _color;
    private readonly Func<byte[], byte[]?> _image;

    /// <param name="color">Maps a colour that is not completely transparent.</param>
    /// <param name="image">Maps encoded pixels to a PNG, or returns null to keep the image.</param>
    internal HtmlRenderColorMap(Func<OfficeColor, OfficeColor> color, Func<byte[], byte[]?> image) {
        _color = value => value.A == 0 ? value : color(value);
        _image = image;
    }

    internal IReadOnlyList<HtmlRenderVisual> Apply(IReadOnlyList<HtmlRenderVisual> visuals) => visuals.Select(Apply).ToArray();

    private HtmlRenderVisual Apply(HtmlRenderVisual visual) {
        if (HtmlRenderLayoutEngine.GetGroupChildren(visual) is { } children) return HtmlRenderLayoutEngine.CloneGroupWithChildren(visual, Apply(children));
        return visual switch {
            HtmlRenderText text => text.MapColors(_color),
            HtmlRenderShape shape => shape.MapColors(_color),
            HtmlRenderDrawing drawing => drawing.MapColors(_color, _image),
            HtmlRenderImage image when _image(image.EncodedBytes) is { } bytes => image.CopyStackingContextTo(new HtmlRenderImage(bytes, "image/png",
                image.X, image.Y, image.Width, image.Height, image.PaintOrder, image.AltText, image.LinkUri, image.Source, image.SourceCrop, image.LayoutY)),
            HtmlRenderImagePattern pattern when _image(pattern.EncodedBytes) is { } bytes => pattern.CopyStackingContextTo(new HtmlRenderImagePattern(bytes, "image/png",
                pattern.Pattern, pattern.MaxTileCount, pattern.PaintOrder, pattern.Source, pattern.LayoutY)),
            _ => visual
        };
    }
}
