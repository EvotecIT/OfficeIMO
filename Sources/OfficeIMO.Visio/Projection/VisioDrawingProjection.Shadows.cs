using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal sealed partial class VisioDrawingProjection {
    private void ProjectShadow(OfficeDrawing drawing, VisioShadowOutlines? outlines, Func<double, double, OfficePoint> map, OfficePoint pin,
        VisioRenderProjection projection) {
        if (outlines == null) return;
        foreach (VisioShapeGeometryPath path in outlines.Filled.Concat(outlines.Stroked).Concat(outlines.Arrows.Select(arrow => arrow.Path))) ChargePoints(path.Points.Count);
        Func<(double X, double Y), OfficePoint> place = outlines.Shadow.Place(point => map(point.X, point.Y), pin, projection.PhysicalDensity);
        if (outlines.Blur(place, projection) is { } blurred) {
            double density = blurred.ChoosePixelsPerUnit(300D / 72D, OfficeBlurredShapeEffect.MaxRasterPixels);
            OfficeRasterImage image = blurred.Render(density, _token);
            ChargeImagePixels(image);
            byte[] bytes = OfficePngWriter.Encode(image, cancellationToken: _token);
            ChargeImageBytes(bytes);
            OfficeTransform toDrawing = blurred.CreateImageTransform(density, 0D, 0D);
            OfficePoint origin = toDrawing.TransformPoint(new OfficePoint(0D, 0D)), corner = toDrawing.TransformPoint(new OfficePoint(image.Width, image.Height));
            drawing.AddImage(bytes, "image/png", new OfficeImageProjection(new OfficeImagePlacement(origin.X, origin.Y, corner.X - origin.X, corner.Y - origin.Y), default),
                new OfficeDrawingImageOptions { ClipX = 0, ClipY = 0, ClipPath = OfficeClipPath.Rectangle(drawing.Width, drawing.Height), Opacity = blurred.Opacity });
            return;
        }
        OfficeColor color = outlines.Shadow.Color;
        OfficePoint Place(double x, double y) => place((x, y));
        var commands = new List<OfficePathCommand>();
        foreach (VisioShapeGeometryPath path in outlines.Filled) AppendFillContour(commands, path, CreateCommands(path, Place, path.IsClosed));
        if (commands.Count > 0) AddPath(drawing, commands, new FillPaint(color, null, null, default), null, 0, null);
        double weight = Math.Max(outlines.Weight * projection.PhysicalDensity, VisioLineRendering.HairlineWidth);
        foreach (VisioShapeGeometryPath path in outlines.Stroked)
            AddPath(drawing, CreateCommands(path, Place, path.IsClosed), default, color, weight,
                VisioLineRendering.GetDashes(outlines.LinePattern, weight, roundCaps: true), rounded: true);
        foreach (VisioArrowOutline arrow in outlines.Arrows) AddArrow(drawing, arrow, color, projection, Place);
    }

    private static OfficePoint Center(List<VisioShapeGeometryPath> paths, Func<double, double, OfficePoint> map) =>
        VisioLineRendering.Center(paths) is (double x, double y) ? map(x, y) : default;
}
