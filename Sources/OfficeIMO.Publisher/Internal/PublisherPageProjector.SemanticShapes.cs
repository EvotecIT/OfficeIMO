using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Internal;

internal sealed partial class PublisherPageProjector {
    /// <summary>Projects authored primitive geometry directly. A positive render canvas does not change a line's logical zero extent.</summary>
    private void ProjectAuthoredShape(PublisherShape shape, OfficeDrawing page) {
        OfficeShape geometry = shape.CreateShape();
        var local = new OfficeDrawing(Math.Max(shape.WidthPoints, 0.01), Math.Max(shape.HeightPoints, 0.01));
        if (HasFill(geometry) || geometry.StrokeColor.HasValue) local.AddShape(geometry, 0, 0);
        TagSourceElements(local, new[] { "publisher-object-" + shape.Id });
        if (shape.XPoints < 0 || shape.YPoints < 0 || shape.XPoints + shape.WidthPoints > page.Width || shape.YPoints + shape.HeightPoints > page.Height)
            _context.Add("PUB_PAGE_BLEED_CLIPPED", "Artwork outside the publication page remains in the scene but is clipped to the printable page in exports.",
                OfficeConversionLossKind.Approximation, PublisherEscherReader.ShapeLocation(shape.Id));
        _context.AccountProjection(local);
        if (local.Elements.Count != 0) page.AddDrawingForClippedRendering(local, shape.XPoints, shape.YPoints, null);
        _projected.Add(shape.Id);
    }
}
