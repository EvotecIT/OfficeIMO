using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

internal sealed partial class VisioDrawingProjection {
    private readonly bool _withShadows;
    private bool _triedShadow;
    private bool _shadowBytesExceeded;
    private int _omittedShadows;
    private string? _omittedShadowLocation;

    /// <summary>
    /// Projects with shadows. When they leave too little of a limit for the rest of the content, projects again without
    /// them, so that a shadow never stops a drawing that fits by itself.
    /// </summary>
    internal static T Run<T>(VisioDrawingOptions options, string? sourceName, CancellationToken token,
        Func<VisioDrawingProjection, T> project, out VisioDrawingConversionReport report) {
        report = new VisioDrawingConversionReport(sourceName);
        var projection = new VisioDrawingProjection(options, report, token, withShadows: true);
        T result;
        try {
            result = project(projection);
        } catch (OfficeLimitExceededException exception) when (projection._triedShadow &&
            exception.LimitName is "MaxGeometryPoints" or "MaxTotalImagePixels" or "MaxTotalImageBytes") {
            report = new VisioDrawingConversionReport(sourceName);
            projection = new VisioDrawingProjection(options, report, token, withShadows: false);
            result = project(projection);
        }
        if (projection._omittedShadows > 0)
            report.Add("VISIO_DRAWING_SHADOW_LIMIT", $"Shadows that would take the drawing over its image or geometry limits are left out: {projection._omittedShadows}.",
                OfficeConversionLossKind.Omission, projection._omittedShadowLocation!);
        return result;
    }

    private void OmitShadow(string location) {
        _omittedShadows++;
        _omittedShadowLocation ??= location;
    }

    private void ProjectShadow(OfficeDrawing drawing, VisioShadowOutlines? outlines, Func<double, double, OfficePoint> map, OfficePoint pin,
        VisioRenderProjection projection, string location) {
        if (outlines == null) return;
        if (!_withShadows) { OmitShadow(location); return; }
        _triedShadow = true;
        long points = outlines.Filled.Concat(outlines.Stroked).Concat(outlines.Arrows.Select(arrow => arrow.Path)).Sum(path => (long)path.Points.Count);
        if (points > _options.MaxGeometryPoints - _points) { OmitShadow(location); return; }
        Func<(double X, double Y), OfficePoint> place = outlines.Shadow.Place(point => map(point.X, point.Y), pin, projection.PhysicalDensity);
        if (outlines.Blur(place, projection) is { } blurred) {
            double density = blurred.ChoosePixelsPerUnit(300D / 72D, OfficeBlurredShapeEffect.MaxRasterPixels);
            // Drawing more pictures only to refuse them would cost time for nothing.
            if (_shadowBytesExceeded || blurred.GetPixelCount(density) > _options.MaxTotalImagePixels - _imagePixels) { OmitShadow(location); return; }
            OfficeRasterImage image = blurred.Render(density, _token);
            byte[] bytes = OfficePngWriter.Encode(image, cancellationToken: _token);
            if (bytes.LongLength > _options.MaxTotalImageBytes - _imageBytes) { _shadowBytesExceeded = true; OmitShadow(location); return; }
            ChargePoints((int)points);
            ChargeImagePixels(image);
            ChargeImageBytes(bytes);
            OfficeTransform toDrawing = blurred.CreateImageTransform(density, 0D, 0D);
            OfficePoint origin = toDrawing.TransformPoint(new OfficePoint(0D, 0D)), corner = toDrawing.TransformPoint(new OfficePoint(image.Width, image.Height));
            drawing.AddImage(bytes, "image/png", new OfficeImageProjection(new OfficeImagePlacement(origin.X, origin.Y, corner.X - origin.X, corner.Y - origin.Y), default),
                new OfficeDrawingImageOptions { ClipX = 0, ClipY = 0, ClipPath = OfficeClipPath.Rectangle(drawing.Width, drawing.Height), Opacity = blurred.Opacity });
            return;
        }
        ChargePoints((int)points);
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
