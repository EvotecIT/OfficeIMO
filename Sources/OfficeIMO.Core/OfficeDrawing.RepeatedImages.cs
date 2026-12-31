namespace OfficeIMO.Drawing;

public sealed partial class OfficeDrawing {
    /// <summary>Adds an image that a drawing shows many times without copying its bytes. It may end outside the drawing, which has to be
    /// clipped, and SVG stores its bytes once.</summary>
    internal OfficeDrawing AddRepeatedImage(byte[] bytes, string contentType, double x, double y, double width, double height, bool interpolate, double opacity = 1D) {
        var item = new OfficeDrawingImage(bytes, contentType, new OfficeImageProjection(new OfficeImagePlacement(x, y, width, height)), null, opacity,
            interpolate, useDataSnapshot: true, decorative: true) { IsRepeated = true };
        _images.Add(item);
        _elements.Add(item);
        return this;
    }
}
