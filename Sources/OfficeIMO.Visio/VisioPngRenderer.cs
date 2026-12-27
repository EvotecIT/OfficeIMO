using System.Globalization;
using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    internal static partial class VisioPngRenderer {

        internal static OfficeRasterImage RenderRaster(VisioPage page, VisioRasterRenderSettings options, VisioRenderLayerVisibility layerVisibility) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (options.PixelsPerInch <= 0D || double.IsNaN(options.PixelsPerInch) || double.IsInfinity(options.PixelsPerInch)) {
                throw new ArgumentOutOfRangeException(nameof(options), "PixelsPerInch must be a finite positive number.");
            }

            if (options.Supersampling < 1 || options.Supersampling > 4) {
                throw new ArgumentOutOfRangeException(nameof(options), "Supersampling must be between 1 and 4.");
            }

            VisioRenderProjection projection = VisioRenderProjection.Create(page, options.PixelsPerInch, options.Supersampling);
            int width = Math.Max(1, (int)Math.Ceiling(projection.WidthInches * options.PixelsPerInch));
            int height = Math.Max(1, (int)Math.Ceiling(projection.HeightInches * options.PixelsPerInch));
            RasterCanvas canvas = new(
                width,
                height,
                options.Supersampling,
                options.BackgroundColor,
                options.Fonts,
                options.TextShapingProvider,
                options.TextShapingLanguage,
                options.ImageDiagnostics,
                options.ImageDiagnosticSource,
                options.CancellationToken);
            foreach (VisioPage contentPage in VisioBackgroundComposition.Resolve(page, options.CancellationToken, options.ImageDiagnostics, options.ImageDiagnosticSource)) {
                canvas.Projection = VisioRenderProjection.CreateForContent(contentPage, page, options.PixelsPerInch, options.Supersampling);
                var contentVisibility = ReferenceEquals(contentPage, page) ? layerVisibility : new VisioRenderLayerVisibility(contentPage, options.LayerMode);
                var textStyles = new VisioNativeTextStyleResolver(contentPage.OwnerDocument, options.CancellationToken, options.ImageDiagnostics, options.ImageDiagnosticSource);
                VisioRenderLabelLayout? labelLayout = options.ResolveConnectorLabelOverlaps
                    ? VisioRenderLabelLayout.Create(contentPage, contentVisibility) : null;
                foreach ((VisioShape? shape, VisioConnector? connector) in contentPage.InDrawingOrder()) {
                    options.CancellationToken.ThrowIfCancellationRequested();
                    if (shape != null) DrawShape(canvas, contentPage, shape, options, textStyles, contentVisibility);
                    else if (connector != null && contentVisibility.IsVisible(connector)) DrawConnector(canvas, contentPage, connector, options, labelLayout, textStyles);
                }
            }

            return OfficeRasterImage.FromRgba32(width, height, canvas.Resolve());
        }

        private static void DrawShape(RasterCanvas canvas, VisioPage page, VisioShape shape, VisioRasterRenderSettings options, VisioNativeTextStyleResolver textStyles, VisioRenderLayerVisibility layerVisibility) {
            options.CancellationToken.ThrowIfCancellationRequested();
            (bool visible, bool overMembers) = VisioLineRendering.GetGroupDisplay(shape);
            visible &= layerVisibility.IsVisible(shape);
            if (visible && !overMembers) DrawShapeContent(canvas, page, shape, options, textStyles);
            foreach (VisioShape child in shape.Children) {
                DrawShape(canvas, page, child, options, textStyles, layerVisibility);
            }
            if (visible && overMembers) DrawShapeContent(canvas, page, shape, options, textStyles);
        }

        private static void DrawShapeContent(RasterCanvas canvas, VisioPage page, VisioShape shape, VisioRasterRenderSettings options, VisioNativeTextStyleResolver textStyles) {
            VisioNativeShapeTransform transform;
            try {
                transform = VisioNativeShapeTransform.Create(shape, options.ImageDiagnostics, options.ImageDiagnosticSource);
            } catch (Exception exception) when (exception is ArgumentException || exception is InvalidDataException) {
                VisioNativeShapeTransform.ReportInvalid(shape, options.ImageDiagnostics, options.ImageDiagnosticSource, exception);
                return;
            }
            string kind = VisioShapeGeometry.ResolveRenderKind(shape);
            bool foreign = VisioForeignImage.IsForeign(shape);
            if (!foreign && shape.Shadow != null) {
                (double X, double Y) Map((double X, double Y) point) {
                    OfficePoint pagePoint = transform.PagePoint(point.X, point.Y);
                    return ToRaster(page, pagePoint.X, pagePoint.Y, canvas.Projection);
                }
                DrawShadow(canvas, VisioShadowOutlines.Create(shape, canvas.Projection.DrawingToPhysical, options.InheritedGeometry),
                    Map, Map((shape.LocPinXInches, shape.LocPinYInches)));
            }
            if (foreign) {
                if (VisioForeignImage.TryGetProjection(shape, page, canvas.Projection.GeometryDensity, options.ImageDiagnostics, options.ImageDiagnosticSource, out OfficeImageProjection projection))
                    canvas.DrawImage(VisioForeignImage.Decode(shape, options.ImageCodec, options.ImageDiagnostics, options.ImageDiagnosticSource, options.CancellationToken), projection.Translate(0, canvas.Projection.ContentOffsetY));
            } else if (VisioLineRendering.TryGetOutlines(shape, canvas.Projection.DrawingToPhysical, options.InheritedGeometry, out List<VisioShapeGeometryPath> preservedPaths, out List<VisioArrowOutline> arrows)) {
                List<RenderedPreservedPath> renderedPaths = new();
                foreach (VisioShapeGeometryPath preservedPath in preservedPaths) {
                    List<(double X, double Y)> points = new();
                    foreach ((double X, double Y) local in preservedPath.Flatten(canvas.Projection.GeometryDensity)) {
                        OfficePoint point = transform.PagePoint(local.X, local.Y);
                        points.Add(ToRaster(page, point.X, point.Y, canvas.Projection));
                    }

                    renderedPaths.Add(new RenderedPreservedPath(preservedPath, points));
                }

                Color fill = shape.FillPattern == 0 ? Color.Transparent : shape.FillColor;
                Func<double, double, Color>? gradientFill = fill.A > 0 ? ResolveGradientFill(page, shape, transform, canvas.Projection) : null;
                Color stroke = HasVisibleLine(shape) ? shape.LineColor : Color.Transparent;
                double strokeWidth = Math.Max(shape.LineWeight * canvas.Projection.PhysicalDensity, 1D);
                List<List<(double X, double Y)>> contours = renderedPaths.Where(path => path.Path.CanFill).Select(path => path.Points).ToList();
                // Fill closes each eligible contour implicitly; stroke closure stays native.
                if (gradientFill != null && contours.Count > 0) canvas.FillPolygonsEvenOdd(contours, gradientFill);
                else if (fill.A > 0 && contours.Count > 0) canvas.FillPolygonsEvenOdd(contours, fill);
                foreach (RenderedPreservedPath renderedPath in renderedPaths) {
                    StrokeRenderedPreservedPath(canvas, renderedPath, stroke, strokeWidth, VisioLineRendering.GetDashes(shape.LinePattern, strokeWidth, roundCaps: true));
                }
                foreach (VisioArrowOutline arrow in arrows) DrawArrow(canvas, arrow, stroke, point => {
                    OfficePoint pagePoint = transform.PagePoint(point.X, point.Y);
                    return ToRaster(page, pagePoint.X, pagePoint.Y, canvas.Projection);
                });
            } else if (kind == "ellipse" || kind == "circle") {
                (double centerX, double centerY) = GetPagePoint(shape, shape.WidthInches / 2D, shape.HeightInches / 2D);
                (double cx, double cy) = ToRaster(page, centerX, centerY, canvas.Projection);
                Func<double, double, Color>? ellipseGradient = FillBuiltinGradient(canvas, page, shape, transform, VisioShapeGeometry.CreateBuiltinEllipsePath(shape).Points);
                canvas.DrawEllipse(
                    cx,
                    cy,
                    Math.Abs(shape.WidthInches * canvas.Projection.GeometryDensity / 2D),
                    Math.Abs(shape.HeightInches * canvas.Projection.GeometryDensity / 2D),
                    shape.FillPattern == 0 || ellipseGradient != null ? Color.Transparent : shape.FillColor,
                    HasVisibleLine(shape) ? shape.LineColor : Color.Transparent,
                    Math.Max(shape.LineWeight * canvas.Projection.PhysicalDensity, 1D),
                    VisioLineRendering.GetDashes(shape.LinePattern, Math.Max(shape.LineWeight * canvas.Projection.PhysicalDensity, 1D), roundCaps: true),
                    ToRasterRotation(Math.Atan2(transform.Matrix.M12, transform.Matrix.M11)),
                    cx,
                    cy);
            } else if (kind == "database") {
                DrawDatabaseShape(canvas, page, shape, transform);
                if (transform.HasReflection) VisioNativeShapeTransform.ReportArtwork(shape, options.ImageDiagnostics, options.ImageDiagnosticSource);
            } else {
                List<(double X, double Y)> local = VisioShapeGeometry.GetBuiltinClosedPath(shape, kind);
                List<(double X, double Y)> points = new();
                for (int i = 0; i < local.Count; i++) {
                    OfficePoint point = transform.PagePoint(local[i].X, local[i].Y);
                    points.Add(ToRaster(page, point.X, point.Y, canvas.Projection));
                }

                if (FillBuiltinGradient(canvas, page, shape, transform, local) == null)
                    canvas.FillPolygon(points, shape.FillPattern == 0 ? Color.Transparent : shape.FillColor);
                double builtinWidth = Math.Max(shape.LineWeight * canvas.Projection.PhysicalDensity, 1D);
                canvas.StrokePolygon(points, HasVisibleLine(shape) ? shape.LineColor : Color.Transparent, builtinWidth, VisioLineRendering.GetDashes(shape.LinePattern, builtinWidth, roundCaps: true));
            }

            if (!foreign && options.RenderStencilArtwork) {
                bool preview = DrawPackagePreviewArtwork(canvas, page, shape, options);
                if (!preview) {
                    DrawStencilArtwork(canvas, page, shape);
                }
                if (transform.HasReflection && (preview || !string.IsNullOrEmpty(VisioStencilArtwork.GetKey(shape))))
                    VisioNativeShapeTransform.ReportArtwork(shape, options.ImageDiagnostics, options.ImageDiagnosticSource);
            }

            if (options.RenderText && VisioTextFramePlacement.ShowsText(shape)) {
                VisioTextStyle? style = VisioTextBackground.Effective(shape);
                VisioTextFramePlacement frame = VisioTextFramePlacement.Resolve(shape, canvas.Projection.DrawingToPhysical, transform);
                (double x, double y) = ToRaster(page, frame.PageX, frame.PageY, canvas.Projection);
                DrawText(
                    canvas,
                    shape.Text!,
                    x,
                    y,
                    style,
                    10D,
                    Math.Max(canvas.Supersampling * 12D, frame.ContentWidth * canvas.Projection.GeometryDensity),
                    Math.Max(canvas.Supersampling * 8D, frame.ContentHeight * canvas.Projection.GeometryDensity),
                    ToRasterRotation(frame.Angle),
                    VisioRichTextProjection.Create(page, shape, canvas.Projection.PhysicalDensity, options.CancellationToken, textStyles));
            }

        }


        private static void StrokeRenderedPreservedPath(
            RasterCanvas canvas,
            RenderedPreservedPath renderedPath,
            Color stroke,
            double strokeWidth,
            double[]? dashes) {
            Color pathStroke = renderedPath.Path.NoLine ? Color.Transparent : stroke;
            if (renderedPath.Path.IsClosed) {
                canvas.StrokePolygon(renderedPath.Points, pathStroke, strokeWidth, dashes);
            } else {
                canvas.StrokePolyline(renderedPath.Points, pathStroke, strokeWidth, dashes);
            }
        }

        private readonly struct RenderedPreservedPath {
            internal RenderedPreservedPath(VisioShapeGeometryPath path, List<(double X, double Y)> points) {
                Path = path;
                Points = points;
            }

            internal VisioShapeGeometryPath Path { get; }

            internal List<(double X, double Y)> Points { get; }
        }

        private static bool HasVisibleLine(VisioShape shape) =>
            shape.LinePattern != 0 && shape.HasLineWeight && shape.LineColor.A > 0;

        private static void DrawDatabaseShape(RasterCanvas canvas, VisioPage page, VisioShape shape, VisioNativeShapeTransform transform) {
            double capHeight = Math.Min(shape.HeightInches * 0.18D, shape.WidthInches * 0.16D);
            double midX = shape.WidthInches / 2D;
            (double topX, double topY) = ToRasterPoint(page, shape, midX, shape.HeightInches - capHeight, canvas.Projection);
            (double bottomX, double bottomY) = ToRasterPoint(page, shape, midX, capHeight, canvas.Projection);
            double radiusX = Math.Max(0.5D, shape.WidthInches * canvas.Projection.GeometryDensity / 2D);
            double radiusY = Math.Max(0.5D, capHeight * canvas.Projection.GeometryDensity);
            Color fill = shape.FillPattern == 0 ? Color.Transparent : shape.FillColor;
            Color stroke = HasVisibleLine(shape) ? shape.LineColor : Color.Transparent;
            double strokeWidth = Math.Max(shape.LineWeight * canvas.Projection.PhysicalDensity, 1D);
            double[]? dashStyle = VisioLineRendering.GetDashes(shape.LinePattern, strokeWidth, roundCaps: true);

            List<(double X, double Y)> body = new() {
                ToRasterPoint(page, shape, 0D, capHeight, canvas.Projection),
                ToRasterPoint(page, shape, 0D, shape.HeightInches - capHeight, canvas.Projection),
                ToRasterPoint(page, shape, shape.WidthInches, shape.HeightInches - capHeight, canvas.Projection),
                ToRasterPoint(page, shape, shape.WidthInches, capHeight, canvas.Projection)
            };

            // The silhouette: half an ellipse above the body and half an ellipse below it.
            List<(double X, double Y)> silhouette = Enumerable.Range(0, 66).Select(i => {
                double angle = Math.PI * (i < 33 ? i : i - 1) / 32D;
                return (midX + midX * Math.Cos(angle), (i < 33 ? shape.HeightInches - capHeight : capHeight) + capHeight * Math.Sin(angle));
            }).ToList();
            if (FillBuiltinGradient(canvas, page, shape, transform, silhouette) != null) fill = Color.Transparent;
            canvas.FillPolygon(body, fill);
            double rasterRotation = ToRasterRotation(shape.Angle);
            canvas.DrawEllipse(bottomX, bottomY, radiusX, radiusY, fill, Color.Transparent, strokeWidth, dashStyle, rasterRotation, bottomX, bottomY);
            canvas.DrawEllipse(topX, topY, radiusX, radiusY, fill, Color.Transparent, strokeWidth, dashStyle, rasterRotation, topX, topY);
            if (stroke.A == 0) {
                return;
            }

            canvas.StrokePolyline(
                new[] {
                    ToRasterPoint(page, shape, 0D, capHeight, canvas.Projection),
                    ToRasterPoint(page, shape, 0D, shape.HeightInches - capHeight, canvas.Projection)
                },
                stroke,
                strokeWidth,
                dashStyle);
            canvas.StrokePolyline(
                new[] {
                    ToRasterPoint(page, shape, shape.WidthInches, capHeight, canvas.Projection),
                    ToRasterPoint(page, shape, shape.WidthInches, shape.HeightInches - capHeight, canvas.Projection)
                },
                stroke,
                strokeWidth,
                dashStyle);
            canvas.DrawEllipse(bottomX, bottomY, radiusX, radiusY, Color.Transparent, stroke, strokeWidth, dashStyle, rasterRotation, bottomX, bottomY);
            canvas.DrawEllipse(topX, topY, radiusX, radiusY, Color.Transparent, stroke, strokeWidth, dashStyle, rasterRotation, topX, topY);
        }

        // Paints a builtin outline with the cached gradient and returns its paint, or returns null for a solid fill.
        private static Func<double, double, Color>? FillBuiltinGradient(RasterCanvas canvas, VisioPage page, VisioShape shape,
            VisioNativeShapeTransform transform, IReadOnlyList<(double X, double Y)> local) {
            if (shape.FillPattern == 0 || shape.FillColor.A == 0) return null;
            Func<double, double, Color>? paint = ResolveGradientFill(page, shape, transform, canvas.Projection);
            if (paint == null) return null;
            var contour = new List<(double X, double Y)>(local.Count);
            foreach ((double X, double Y) point in local) {
                OfficePoint pagePoint = transform.PagePoint(point.X, point.Y);
                contour.Add(ToRaster(page, pagePoint.X, pagePoint.Y, canvas.Projection));
            }
            canvas.FillPolygonsEvenOdd(new List<List<(double X, double Y)>> { contour }, paint);
            return paint;
        }

        // Cached FillGradient stops shared with the SVG and Drawing projections.
        private static Func<double, double, Color>? ResolveGradientFill(VisioPage page, VisioShape shape, VisioNativeShapeTransform transform, VisioRenderProjection projection) =>
            VisioFillGradient.TryResolve(shape, out VisioFillGradient? gradient, out _)
                ? gradient!.CreatePaint(shape, (x, y) => {
                    OfficePoint point = transform.PagePoint(x, y);
                    (double rx, double ry) = ToRaster(page, point.X, point.Y, projection);
                    return new OfficePoint(rx, ry);
                })
                : null;

        private static void DrawConnector(RasterCanvas canvas, VisioPage page, VisioConnector connector, VisioRasterRenderSettings options, VisioRenderLabelLayout? labelLayout, VisioNativeTextStyleResolver textStyles) {
            List<(double X, double Y)> pagePoints = GetConnectorPoints(connector);
            bool visibleLine = VisioConnectorGeometry.HasVisibleLine(connector);
            List<VisioShapeGeometryPath> outlines = VisioLineRendering.GetOutlines(connector, canvas.Projection.DrawingToPhysical, options.InheritedGeometry, out List<VisioArrowOutline> arrows, out _);
            (double X, double Y) Map((double X, double Y) point) => ToRaster(page, point.X, point.Y, canvas.Projection);
            if (VisioShadowOutlines.Create(connector, outlines, arrows) is { } shadow)
                DrawShadow(canvas, shadow, Map, VisioLineRendering.Center(outlines) is { } center ? Map(center) : default);
            List<VisioShapeGeometryPath> filled = VisioConnectorGeometry.GetFilledOutlines(connector, outlines);
            if (filled.Count > 0) canvas.FillPolygonsEvenOdd(filled.Select(path => path.Flatten(canvas.Projection.GeometryDensity).Select(Map).ToList()).ToList(), connector.LoadedFillColor);
            if (visibleLine) {
                double weight = Math.Max(connector.LineWeight * canvas.Projection.PhysicalDensity, 1D);
                double[]? dashes = VisioLineRendering.GetDashes(connector.LinePattern, weight, roundCaps: true);
                foreach (VisioShapeGeometryPath path in outlines)
                    StrokeRenderedPreservedPath(canvas, new RenderedPreservedPath(path, path.Flatten(canvas.Projection.GeometryDensity).Select(Map).ToList()), connector.LineColor, weight, dashes);
                foreach (VisioArrowOutline arrow in arrows) DrawArrow(canvas, arrow, connector.LineColor, Map);
            }

            if (options.RenderConnectorLabels && !string.IsNullOrEmpty(connector.Label)) {
                VisioRenderConnectorLabelPlacement label = labelLayout?.Resolve(connector, pagePoints) ?? VisioRenderLabelLayout.ResolveUnadjusted(connector, pagePoints, canvas.Projection);
                (double labelCenterX, double labelCenterY) = VisioConnectorGeometry.GetLabelCenter(connector, label.X, label.Y, label.Width, label.Height, canvas.Projection.DrawingToPhysical);
                (double x, double y) = ToRaster(page, labelCenterX, labelCenterY, canvas.Projection);
                double maxWidth = label.Width * canvas.Projection.GeometryDensity;
                double maxHeight = label.Height * canvas.Projection.GeometryDensity;
                DrawText(canvas, connector.Label!, x, y, VisioTextBackground.Effective(connector), 9D, maxWidth, maxHeight,
                    ToRasterRotation(VisioConnectorLabelFrame.ResolveAngle(connector)),
                    VisioRichTextProjection.Create(page, connector, canvas.Projection.PhysicalDensity, options.CancellationToken, textStyles));
            }
        }

        private static void DrawArrow(RasterCanvas canvas, VisioArrowOutline arrow, Color color, Func<(double X, double Y), (double X, double Y)> map) {
            List<(double X, double Y)> points = arrow.Path.Flatten(canvas.Projection.GeometryDensity).Select(map).ToList();
            if (arrow.Filled) canvas.FillPolygon(points, color);
            else StrokeRenderedPreservedPath(canvas, new RenderedPreservedPath(arrow.Path, points), color,
                Math.Max(arrow.StrokeWidth * canvas.Projection.GeometryDensity, 1D), null);
        }

    }
}
