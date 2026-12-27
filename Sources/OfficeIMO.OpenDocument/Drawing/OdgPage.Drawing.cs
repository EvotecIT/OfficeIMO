using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdgPage {
    /// <summary>Projects supported backgrounds, master artwork and page shapes, applying transforms and layer visibility.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the <see cref="OdfConversionReport"/>. Cancellation is checked before each shape and nested group.</remarks>
    public OfficeDrawing ToDrawing(OdgDrawingOptions? options = null, CancellationToken cancellationToken = default) {
        OdgDrawingOptions effective = OdgDrawingOptions.CreateEffective(options);
        return OfficeReportDelivery.Run(effective, (out OfficeConversionReport report) => {
            OdfConversionResult<OfficeDrawing> projected = ConvertToDrawing(OfficeLossPolicy.Report, effective.ForPrint, cancellationToken, 0, 0,
                new OdfDateTimeFieldProjection(_document, effective.DateTimeFields), effective.RenderingProfile, null);
            report = projected.Report;
            return projected.ApplyPolicy(effective.LossPolicy).Value;
        });
    }

    /// <summary>Projects the page with a renderer's profile and returns the report with it, for image export.</summary>
    internal OdfConversionResult<OfficeDrawing> ConvertToDrawing(OfficeRenderingProfile renderingProfile, CancellationToken cancellationToken) =>
        ConvertToDrawing(OfficeLossPolicy.Report, false, cancellationToken, 0, 0, new OdfDateTimeFieldProjection(_document, null), renderingProfile, null);

    // The document projection already knows each page's position in its operation-local snapshot.
    internal OdfConversionResult<OfficeDrawing> ConvertToDrawing(OfficeLossPolicy lossPolicy, bool forPrint,
        CancellationToken cancellationToken, int logicalPageNumber, int logicalPageCount, OdfDateTimeFieldProjection dateTimeFields,
        OfficeRenderingProfile? renderingProfile, OfficeDrawingTextMetrics? layoutMetrics) {
        cancellationToken.ThrowIfCancellationRequested();
        var report = new OdfConversionReport("ODG", "OfficeDrawing");
        var drawing = new OfficeDrawing(Width.ToPoints(), Height.ToPoints());
        ApplyDrawingProfile(drawing, renderingProfile);
        ProjectBackground(drawing, report, cancellationToken);
        var fields = new DrawingFieldContext(this, logicalPageNumber, logicalPageCount, dateTimeFields, cancellationToken);
        if (Master is XElement textMaster)
            PrepareTextFrames(new OdgShapes(_document, textMaster), drawing, report, EffectiveLayers, forPrint, cancellationToken, fields, layoutMetrics);
        PrepareTextFrames(Shapes, drawing, report, EffectiveLayers, forPrint, cancellationToken, fields, layoutMetrics);
        if (Master is XElement master) {
            ProjectShapes(new OdgShapes(_document, master), drawing, report, EffectiveLayers, forPrint, OfficeTransform.Identity, cancellationToken, fields, layoutMetrics);
        }
        ProjectShapes(Shapes, drawing, report, EffectiveLayers, forPrint, OfficeTransform.Identity, cancellationToken, fields, layoutMetrics);
        ReportComments(report);
        return new OdfConversionResult<OfficeDrawing>(drawing, report).ApplyPolicy(lossPolicy);
    }

    private static void ProjectShapes(OdgShapes shapes, OfficeDrawing drawing, OdfConversionReport report, OdgLayers layers, bool forPrint, OfficeTransform parentTransform, CancellationToken cancellationToken, DrawingFieldContext fields, OfficeDrawingTextMetrics? layoutMetrics) {
        foreach (OdgShape shape in shapes.InPaintOrder()) {
            cancellationToken.ThrowIfCancellationRequested();
            string feature = "shape:" + shape.Name;
            try {
                if (shape.Layer is string layerName) {
                    OdgLayer? layer = layers.Find(layerName);
                    if (layer == null) report.Add("layer:" + layerName, OdfConversionMappingStatus.Approximated, message: "Undefined layer is treated as visible.");
                    else if (!layer.IsVisible(forPrint)) continue;
                }
                OfficeTransform transform = OdfDrawingTransform.Parse(shape.NativeTransform).Then(parentTransform);
                if (shape.IsGroup) {
                    if (shape.HasOpacityGradient || shape.FillOpacity < 1D || shape.StrokeOpacity < 1D)
                        report.Add(feature + ":group-opacity", OdfConversionMappingStatus.Unsupported,
                            message: "Group paint opacity is preserved in ODF but is not applied to child shapes in this projection.");
                    ProjectShapes(shape.Children, drawing, report, layers, forPrint, transform, cancellationToken, fields, layoutMetrics); continue;
                }
                double x, y, w, h;
                OfficeShape? geometry = null;
                OdfEnhancedGeometry? enhanced = null;
                IReadOnlyList<OfficePathCommand>? linePath = null;
                if (shape.ElementName is "line" or "connector") {
                    OdgShape routeShape = shape.IsConnector ? shape.WithProjectionBounds(fields.ProjectedFrameBounds) : shape;
                    if (shape.IsConnector && (shape.ConnectorKind != OdgConnectorKind.Line || shape.Element.Attribute(OdfNamespaces.Svg + "d") != null)) {
                        IReadOnlyList<OfficePathCommand> path = routeShape.ReadConnectorRoute(report, feature);
                        linePath = path;
                        var positions = OdgShape.ConnectorPathPoints(path).ToArray();
                        x = positions.Min(point => point.X); y = positions.Min(point => point.Y);
                        w = positions.Max(point => point.X) - x; h = positions.Max(point => point.Y) - y;
                        geometry = OfficeShape.Path(Math.Max(w, 0.001), Math.Max(h, 0.001), path.Select(command => command.Translate(x, y)));
                    } else {
                        double x1 = routeShape.X1.ToPoints(), y1 = routeShape.Y1.ToPoints(), x2 = routeShape.X2.ToPoints(), y2 = routeShape.Y2.ToPoints();
                        x = Math.Min(x1, x2); y = Math.Min(y1, y2); w = Math.Abs(x2 - x1); h = Math.Abs(y2 - y1);
                        geometry = OfficeShape.Line(x1 - x, y1 - y, x2 - x, y2 - y);
                        linePath = new[] { OfficePathCommand.MoveTo(x1, y1), OfficePathCommand.LineTo(x2, y2) };
                    }
                    if (shape.UsesAutomaticGlue) report.Add(feature + ":automatic-glue", OdfConversionMappingStatus.Approximated,
                        message: "Automatic attachment retains a saved edge center when valid, otherwise selects the nearest edge center; native obstacle routing is not recalculated.");
                } else if (shape.ElementName == "custom-shape") {
                    OfficeRect bounds = shape.ReadDeclaredBounds();
                    x = bounds.Left.ToPoints(); y = bounds.Top.ToPoints(); w = bounds.Width.ToPoints(); h = bounds.Height.ToPoints();
                    enhanced = ReadEnhancedGeometry(shape, w, h, report, feature);
                } else if (shape.ElementName is "rect" or "ellipse" or "circle" || shape.HasLocalGeometry || shape.IsImage || shape.Element.Element(OdfNamespaces.Draw + "text-box") != null) {
                    OfficeRect bounds = shape.ReadDeclaredBounds();
                    x = bounds.Left.ToPoints(); y = bounds.Top.ToPoints(); w = bounds.Width.ToPoints(); h = bounds.Height.ToPoints();
                    if (!shape.IsImage) geometry = shape.CreateDrawingGeometry(w, h);
                } else if (OdfTextTraversal.Paragraphs(shape.TextRoot).Any()) {
                    OfficeRect bounds = shape.ReadDeclaredBounds();
                    x = bounds.Left.ToPoints(); y = bounds.Top.ToPoints(); w = bounds.Width.ToPoints(); h = bounds.Height.ToPoints();
                    report.Add(feature, OdfConversionMappingStatus.Skipped, message: "Native " + shape.ElementName + " geometry is preserved in ODG but not projected; supported text is projected separately.");
                } else if (shape.ElementName == "a") {
                    ProjectShapes(new OdgShapes(fields.Document, shape.Element), drawing, report, layers, forPrint, transform, cancellationToken, fields, layoutMetrics); continue;
                } else if (TryProjectFallbackText(fields.Document, shape, drawing, transform, cancellationToken)) {
                    report.Add(feature, OdfConversionMappingStatus.Approximated, message: "Only the text of native " + shape.ElementName + " is drawn; its layout is preserved in ODG but not projected."); continue;
                } else {
                    report.Add(feature, OdfConversionMappingStatus.Skipped, message: "Native " + shape.ElementName + " is preserved in ODG but not projected."); continue;
                }
                var local = new OfficeDrawing(Math.Max(w, 0.001), Math.Max(h, 0.001));
                CopyDrawingResources(drawing, local);
                if (fields.PreparedTextFrames.TryGetValue(shape.Element, out TextFrameProjection text)) {
                    w = text.Width; h = text.Height; x += text.FrameLeft; y += text.FrameTop;
                    local = new OfficeDrawing(Math.Max(w, 0.001), Math.Max(h, 0.001));
                    CopyDrawingResources(drawing, local);
                    // A zero-area ordinary frame has no rectangle paint. Keep the
                    // semantic size for clipping without inventing a tiny shape or
                    // weakening the shared positioned-shape size contract.
                    geometry = w == 0D || h == 0D ? null : shape.CreateDrawingGeometry(w, h);
                }
                bool imageProjected = false;
                OfficePoint corner = default;
                ReportUnselectedFrameText(shape, report, feature);
                if (shape.IsImage) {
                    byte[]? data = shape.ToBytes();
                    if (!TryReadProjectedImage(data, cancellationToken, out OfficeImageInfo image, out int svgLosses, out string? omitted)) {
                        report.Add(feature, OdfConversionMappingStatus.Skipped, message: "Image bytes are unavailable or outside the renderable profile; external references are not fetched.");
                    } else {
                        if (svgLosses > 0) report.Add(feature + ":svg-content", OdfConversionMappingStatus.Unsupported,
                            message: "The shared SVG renderer omits or approximates " + svgLosses.ToString(CultureInfo.InvariantCulture) + " unsupported declarations; source bytes are preserved.");
                        if (omitted != null) report.Add(feature + ":metafile-content", OdfConversionMappingStatus.Unsupported,
                            message: OfficeMetafileSvgConverter.DescribeOmission(omitted) + " Source bytes are preserved.");
                        OfficeImageProjection? projection = ProjectImageCrop(shape, image, w, h, report);
                        projection = ProjectImageMirror(shape, fields.PageNumber, projection, w, h, report);
                        if (projection.HasValue) {
                            local.AddImage(data!, image.ContentType, projection.Value, new OfficeDrawingImageOptions { Opacity = shape.ImageOpacity ?? 1D });
                            imageProjected = true;
                        }
                    }
                } else if (enhanced != null || geometry != null) {
                    List<ShapePart> parts = enhanced != null ? CreateShapeParts(enhanced, w, h) : new List<ShapePart> { new(geometry!) };
                    corner = FitShapeCanvas(parts);
                    if (parts.Count > 0 && parts[0].Geometry.Kind == OfficeShapeKind.Path && (parts[0].Geometry.Width > local.Width || parts[0].Geometry.Height > local.Height)) {
                        local = new OfficeDrawing(parts[0].Geometry.Width, parts[0].Geometry.Height);
                        CopyDrawingResources(drawing, local);
                    }
                    PaintShapeParts(shape, parts, local, report, transform);
                    geometry = parts.Select(part => part.Geometry).FirstOrDefault(part => part.StrokeColor.HasValue) ?? parts.FirstOrDefault()?.Geometry;
                }
                if (text.Drawing == null && shape.ElementName is not ("line" or "connector")) {
                    var area = enhanced?.TextArea ?? (0D, 0D, w, h);
                    var canvas = new OfficeDrawing(Math.Max(area.Item3, 0.001), Math.Max(area.Item4, 0.001));
                    CopyDrawingResources(drawing, canvas);
                    text = ProjectText(shape, canvas, report, area.Item3, area.Item4, fields, cancellationToken: cancellationToken, layoutMetrics: layoutMetrics)
                        .Move(area.Item1, area.Item2);
                }
                if (text.Drawing is { Elements.Count: > 0 } caption) {
                    // Text can be larger than its shape. It overflows the edges its alignment leaves free.
                    double captionLeft = text.Left - text.FrameLeft - corner.X, captionTop = text.Top - text.FrameTop - corner.Y;
                    double left = Math.Min(0D, captionLeft), top = Math.Min(0D, captionTop);
                    double right = Math.Max(local.Width, captionLeft + caption.Width), bottom = Math.Max(local.Height, captionTop + caption.Height);
                    if (left < 0D || top < 0D || right > local.Width || bottom > local.Height) {
                        // Placed content must fit after rounding too.
                        var larger = new OfficeDrawing(Math.Max(right - left, Math.Max(-left + local.Width, captionLeft - left + caption.Width)),
                            Math.Max(bottom - top, Math.Max(-top + local.Height, captionTop - top + caption.Height)));
                        CopyDrawingResources(drawing, larger);
                        larger.AddDrawing(local, -left, -top);
                        local = larger;
                        corner = new OfficePoint(corner.X + left, corner.Y + top);
                        captionLeft -= left; captionTop -= top;
                    }
                    local.AddDrawing(caption, captionLeft, captionTop);
                }
                x += corner.X; y += corner.Y;
                if (geometry != null && (transform != OfficeTransform.Identity || x < 0 || y < 0 || x + local.Width > drawing.Width || y + local.Height > drawing.Height)) {
                    local = ExpandStrokeCanvas(local, geometry, out double left, out double top);
                    x -= left; y -= top;
                }
                if (transform == OfficeTransform.Identity && x >= 0 && y >= 0 && x + local.Width <= drawing.Width && y + local.Height <= drawing.Height)
                    drawing.AddDrawing(local, x, y);
                else drawing.AddEffectDrawing(local, OfficeTransform.Translate(x, y).Then(transform));
                if (geometry != null || imageProjected)
                    report.Add(feature, OdfConversionMappingStatus.Approximated, message: "Geometry, transforms, supported fill, solid or dashed stroke, caps and joins with uniform opacity and supported image cropping and horizontal mirroring are projected; advanced graphic styles, effects and metadata are not reproduced.");
                if (linePath != null) ProjectLineText(shape, drawing, report, linePath, transform, fields, cancellationToken, layoutMetrics);
            } catch (Exception exception) when (exception is FormatException || exception is ArgumentException || exception is NotSupportedException || exception is InvalidDataException || exception is OverflowException || exception is OfficeLimitExceededException) {
                report.Add(feature, OdfConversionMappingStatus.Skipped, message: exception.Message);
            }
        }
    }
    private static void ApplyPaint(OdgShape source, OfficeShape target, OdfConversionReport report, OfficeTransform transform, bool fillsOpenPaths = false) {
        target.FillColor = ToColor(source.FillColor); target.StrokeColor = ToColor(source.StrokeColor); target.StrokeWidth = source.StrokeWidth?.ToPoints() ?? 1;
        target.FillOpacity = ReadFillOpacity(source, report); target.StrokeOpacity = source.StrokeOpacity;
        if (target.StrokeColor.HasValue && target.StrokeWidth == 0) {
            target.StrokeWidth = 0.25;
            report.Add("hairline-stroke", OdfConversionMappingStatus.Approximated, message: "A device-dependent zero-width stroke is projected as a 0.25 point line.");
        }
        target.FillRule = source.FillRule;
        ApplyGradientFill(source, target, report, transform, fillsOpenPaths);
        if (target.StrokeColor.HasValue) {
            OdfStrokeDashPattern? dash = null;
            try { dash = source.ResolveStrokeDash(); }
            catch (Exception exception) when (exception is ArgumentException or InvalidDataException) {
                report.Add("shape:" + source.Name + ":stroke-dash", OdfConversionMappingStatus.Unsupported, message: "The line is drawn without dashes. " + exception.Message);
            }
            target.StrokeLineCap = source.StrokeLineCap ?? (dash?.RoundCaps == true ? OfficeStrokeLineCap.Round : OfficeStrokeLineCap.Butt);
            target.StrokeLineJoin = source.StrokeLineJoin ?? OfficeStrokeLineJoin.Round;
            if (dash != null) target.StrokeDashArray(dash.Resolve(target.StrokeWidth));
            if (source.HasStackedStrokeDashes) report.Add("shape:" + source.Name + ":stacked-dashes", OdfConversionMappingStatus.Unsupported,
                message: "Additional overlaid stroke-dash definitions are preserved but only the primary stroke is projected.");
        }
    }
    private static double? ReadFillOpacity(OdgShape shape, OdfConversionReport report) {
        if (!shape.HasOpacityGradient) return shape.FillOpacity;
        report.Add("shape:" + shape.Name + ":opacity-gradient", OdfConversionMappingStatus.Unsupported,
            message: "Opacity gradients are preserved in ODF but projected with an opaque fill.");
        return null;
    }
    private static OfficeColor? ToColor(OdfColor? color) => color.HasValue ? OfficeColor.Parse(color.Value.ToString()) : (OfficeColor?)null;
}
