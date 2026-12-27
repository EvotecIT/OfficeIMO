namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-free raster renderer for <see cref="OfficeDrawing"/> scenes.
/// </summary>
internal static partial class OfficeDrawingRasterRenderer {
    /// <summary>
    /// Renders a drawing to an RGBA raster image.
    /// </summary>
    public static OfficeRasterImage Render(OfficeDrawing drawing, double scale = 1D, OfficeColor? background = null) {
        return Render(drawing, new OfficeDrawingRasterRenderOptions { Scale = scale, Background = background });
    }

    /// <summary>Renders a drawing with an optional external image codec.</summary>
    public static OfficeRasterImage Render(OfficeDrawing drawing, OfficeDrawingRasterRenderOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        return RenderCore(drawing, options, options.Scale, options.Scale);
    }

    /// <summary>
    /// Renders the pixel rectangle <paramref name="x"/>, <paramref name="y"/>, <paramref name="width"/> by
    /// <paramref name="height"/> of the image <see cref="Render(OfficeDrawing, OfficeDrawingRasterRenderOptions)"/>
    /// produces, so tiles of one drawing at one scale join without seams. Each tile is held to
    /// <see cref="OfficeDrawingRasterRenderOptions.MaxRasterPixels"/> on its own.
    /// </summary>
    internal static OfficeRasterImage RenderRegion(OfficeDrawing drawing, OfficeDrawingRasterRenderOptions options,
        int x, int y, int width, int height) {
        ArgumentNullException.ThrowIfNull(drawing);
        ArgumentNullException.ThrowIfNull(options);
        double scale = options.Scale;
        if (scale <= 0D || double.IsNaN(scale) || double.IsInfinity(scale))
            throw new ArgumentOutOfRangeException(nameof(options), "Scale must be a finite positive number.");
        double fullWidth = Math.Max(1D, OfficeRasterScaleLimiter.CeilingPixels(drawing.Width * scale));
        double fullHeight = Math.Max(1D, OfficeRasterScaleLimiter.CeilingPixels(drawing.Height * scale));
        if (width <= 0 || height <= 0 || x < 0 || y < 0 || x + (double)width > fullWidth || y + (double)height > fullHeight)
            throw new ArgumentOutOfRangeException(nameof(width), "The region must lie within the rendered drawing.");
        if ((long)width * height > options.MaxRasterPixels)
            throw OfficeImageRasterLimit.Exceeded(scale, (long)width * height, options.MaxRasterPixels, int.MaxValue);
        // The drawing moves so the region's corner is the origin; the canvas clips everything outside it.
        var viewport = new OfficeDrawing(width / scale, height / scale) {
            TextShapingProvider = drawing.TextShapingProvider,
            TextShapingLanguage = drawing.TextShapingLanguage,
            SharesNestedContent = true
        };
        viewport.AddDrawingForClippedRendering(drawing.CreateCompositionSource(), -x / scale, -y / scale, null);
        if (drawing.PostCompositionColorTransform != null)
            viewport.SetPostCompositionColorTransform(drawing.PostCompositionColorTransform);
        return RenderCore(viewport, options, scale, scale, fonts: options.InheritedFonts ?? drawing.Fonts,
            pixelWidth: width, pixelHeight: height);
    }

    private static OfficeRasterImage RenderCore(OfficeDrawing drawing, OfficeDrawingRasterRenderOptions options,
        double scaleX, double scaleY, OfficeRasterExportPlan? allocationPlan = null, OfficeFontFaceCollection? fonts = null,
        int pixelWidth = 0, int pixelHeight = 0) {
        ArgumentNullException.ThrowIfNull(drawing);

        ArgumentNullException.ThrowIfNull(options);
        options.CancellationToken.ThrowIfCancellationRequested();
        double scale = options.Scale;

        if (scale <= 0D || double.IsNaN(scale) || double.IsInfinity(scale)) {
            throw new ArgumentOutOfRangeException(nameof(scale), "Scale must be a finite positive number.");
        }
        if (options.MaxRasterPixels <= 0L) {
            throw new ArgumentOutOfRangeException(nameof(options.MaxRasterPixels), "Maximum raster pixels must be positive.");
        }
        if (options.MaxClipEdgeChecks <= 0L) {
            throw new ArgumentOutOfRangeException(nameof(options.MaxClipEdgeChecks), "Maximum clip edge checks must be positive.");
        }

        bool uniform = scaleX == scale && scaleY == scale;
        OfficeRasterExportPlan? plan = pixelWidth > 0 ? null : allocationPlan ?? OfficeRasterExportPlanner.Resolve(
            uniform ? drawing.Width : drawing.Width * scaleX,
            uniform ? drawing.Height : drawing.Height * scaleY,
            OfficeImageExportFormat.Png,
            new OfficeImageExportOptions {
                Scale = uniform ? scale : 1D,
                MaxRasterPixels = options.MaxRasterPixels,
                RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw
            });

        // A region gives its exact size; dividing it by the scale and rounding up again could add a pixel.
        int width = plan?.Limit.PixelWidth ?? pixelWidth;
        int height = plan?.Limit.PixelHeight ?? pixelHeight;
        OfficeRasterImage image = OfficeRasterImage.CreateTransient(width, height, options.Background);
        options.InitialSurface?.PixelBuffer.AsSpan(0, checked(width * height * 4)).CopyTo(image.PixelBuffer);
        OfficeRasterCanvas canvas = new OfficeRasterCanvas(
            image,
            font: null,
            fonts: fonts ?? options.InheritedFonts ?? drawing.Fonts,
            textShapingProvider: options.TextShapingProvider ?? drawing.TextShapingProvider,
            textShapingLanguage: options.TextShapingLanguage ?? drawing.TextShapingLanguage,
            diagnosticSink: options.DiagnosticSink,
            diagnosticSource: options.DiagnosticSource,
            cancellationToken: options.CancellationToken,
            // A nested surface draws with the fonts its canvas already took a copy of.
            shareFonts: fonts != null && options.TransformedTextBudget != null);
        canvas.FontMetricScale = scale;
        canvas.PdfRasterConventions = options.PdfRasterConventions;
        canvas.SetCoordinateScale(scaleX / scale, scaleY / scale);
        if (options.TransformedTextBudget != null) canvas.ShareTransformedTextBudget(options.TransformedTextBudget);
        else if (options.LimitRasterPaintWork) canvas.TransformedTextBudget.LimitPaintWork((long)width * height);
        canvas.ImageCache = options.ImageCache;
        canvas.RendersCoverageOnly = options.RendersCoverageOnly;
        IOfficeRasterImageCodec? imageCodec = options.ThrowOnImageDecodeFailure
            ? new RequiredImageCodec(options.ImageCodec, options.MaxRasterPixels, options.CancellationToken)
            : options.ImageCodec;
        canvas.MaximumClipRasterPixels = options.MaxRasterPixels;
        canvas.MaxClipEdgeChecks = options.MaxClipEdgeChecks;
        RenderElements(canvas, drawing.Elements, scale, imageCodec, options.MaxRasterPixels, options.CancellationToken);

        ApplyPostCompositionColorTransform(image, drawing.PostCompositionColorTransform, options.CancellationToken);
        return image;
    }

    private static void RenderElements(
        OfficeRasterCanvas canvas,
        IEnumerable<OfficeDrawingElement> elements,
        double scale,
        IOfficeRasterImageCodec? imageCodec,
        long maximumRasterPixels,
        System.Threading.CancellationToken cancellationToken) {
        foreach (OfficeDrawingElement element in elements) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!canvas.PdfRasterConventions) {
                RenderElement(canvas, element, scale, imageCodec, maximumRasterPixels, cancellationToken);
                continue;
            }
            // Like PDF viewers, a page render omits one element whose coverage work exceeds the raster limit instead of
            // failing the page. Rows painted before the limit was reached stay painted; the sink records the omission.
            try {
                RenderElement(canvas, element, scale, imageCodec, maximumRasterPixels, cancellationToken);
            } catch (OfficeRasterWorkLimitException exception) {
                canvas.DiagnosticSink?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Warning,
                    OfficeRasterWorkLimitException.DiagnosticCode, exception.Message, canvas.DiagnosticSource,
                    OfficeConversionLossKind.Omission));
            }
        }
    }

    private static void RenderElement(
        OfficeRasterCanvas canvas,
        OfficeDrawingElement element,
        double scale,
        IOfficeRasterImageCodec? imageCodec,
        long maximumRasterPixels,
        System.Threading.CancellationToken cancellationToken) {
        if (element is OfficeDrawingShape shape) {
            RenderShape(canvas, shape, scale, maximumRasterPixels);
        } else if (element is OfficeDrawingText text) {
            bool preserve = canvas.PreservePaintedGlyphOrder;
            canvas.PreservePaintedGlyphOrder = text.PreservesPaintedGlyphs;
            try {
                RenderText(canvas, text, scale, maximumRasterPixels);
            } finally {
                canvas.PreservePaintedGlyphOrder = preserve;
            }
        } else if (element is OfficeDrawingRichText richText) {
            RenderRichText(canvas, richText, scale);
        } else if (element is OfficeDrawingImage drawingImage) {
            RenderImage(canvas, drawingImage, scale, imageCodec, maximumRasterPixels, cancellationToken);
        } else if (element is OfficeDrawingImagePattern imagePattern) {
            RenderImagePattern(canvas, imagePattern, scale, imageCodec, maximumRasterPixels, cancellationToken);
        } else if (element is OfficeDrawingTilingPattern tilingPattern) {
            RenderTilingPattern(canvas, tilingPattern, scale, imageCodec, maximumRasterPixels, cancellationToken);
        } else if (element is OfficeDrawingGroup drawingGroup) {
            RenderGroup(canvas, drawingGroup, scale, imageCodec, maximumRasterPixels, cancellationToken);
        } else if (element is OfficeDrawingEffectGroup effectGroup) {
            RenderEffectGroup(canvas, effectGroup, scale, imageCodec, maximumRasterPixels, cancellationToken);
        }
    }

    /// <summary>
    /// Renders a drawing to PNG bytes.
    /// </summary>
    public static byte[] ToPng(OfficeDrawing drawing, double scale = 1D, OfficeColor? background = null) =>
        OfficePngWriter.Encode(Render(drawing, scale, background));

    /// <summary>Renders a drawing to PNG bytes with an optional external image codec and cancellation through encoding.</summary>
    public static byte[] ToPng(OfficeDrawing drawing, OfficeDrawingRasterRenderOptions options) =>
        OfficePngWriter.Encode(Render(drawing, options), cancellationToken: options.CancellationToken);

    private static void RenderGroup(
        OfficeRasterCanvas canvas,
        OfficeDrawingGroup drawingGroup,
        double scale,
        IOfficeRasterImageCodec? imageCodec,
        long maximumRasterPixels,
        System.Threading.CancellationToken cancellationToken) {
        if (drawingGroup.ClipPath.Kind == OfficeClipPathKind.Empty) return;
        canvas = canvas.WithDrawingTextProfile(drawingGroup.InnerDrawing);
        using (PushGroupClip(canvas, drawingGroup, scale)) {
            if (drawingGroup.InnerDrawing.PostCompositionColorTransform != null) {
                OfficeTransform placement = OfficeTransform.Translate(
                    drawingGroup.X + drawingGroup.ContentOffsetX, drawingGroup.Y + drawingGroup.ContentOffsetY);
                if (drawingGroup.FrameTransform.HasValue && drawingGroup.FrameTransform.Value.HasTransform)
                    placement = placement.Then(drawingGroup.FrameTransform.Value.CreateDestinationTransform());
                RenderEffectGroup(canvas, new OfficeDrawingEffectGroup(drawingGroup.InnerDrawing, placement),
                    scale, imageCodec, maximumRasterPixels, cancellationToken);
                return;
            }
            var translated = new OfficeDrawing(
                Math.Max(1D, canvas.Width / scale),
                Math.Max(1D, canvas.Height / scale)) { SharesNestedContent = true };
            double contentX = drawingGroup.X + drawingGroup.ContentOffsetX;
            double contentY = drawingGroup.Y + drawingGroup.ContentOffsetY;
            if (drawingGroup.FrameTransform.HasValue && drawingGroup.FrameTransform.Value.HasTransform) {
                translated.AddDrawingForClippedRendering(drawingGroup.InnerDrawing, contentX, contentY, drawingGroup.FrameTransform.Value);
            } else {
                translated.AddDrawingForClippedRendering(drawingGroup.InnerDrawing, contentX, contentY, null);
            }

            RenderElements(canvas, translated.Elements, scale, imageCodec, maximumRasterPixels, cancellationToken);
        }
    }

    private static IDisposable PushGroupClip(OfficeRasterCanvas canvas, OfficeDrawingGroup drawingGroup, double scale) {
        IDisposable primary = PushGroupPrimaryClip(canvas, drawingGroup, scale);
        if (drawingGroup.ClipPath.Intersections.Count == 0) return primary;
        OfficeTransform? transform = drawingGroup.FrameTransform.HasValue && drawingGroup.FrameTransform.Value.HasTransform
            ? drawingGroup.FrameTransform.Value.CreateDestinationTransform()
            : null;
        return PushClipIntersections(canvas, drawingGroup.ClipPath, primary,
            contour => TransformGroupClipContour(drawingGroup, contour, scale, transform));
    }

    private static IDisposable PushGroupPrimaryClip(OfficeRasterCanvas canvas, OfficeDrawingGroup drawingGroup, double scale) {
        IReadOnlyList<IReadOnlyList<OfficePoint>> contours = CreateGroupClipContours(drawingGroup, scale);
        if (contours.Count > 0) {
            return contours.Count == 1 && drawingGroup.ClipPath.Kind != OfficeClipPathKind.Path
                ? PushSingleContourClip(canvas, drawingGroup.ClipPath.Kind, contours[0])
                : PushClipPolygons(canvas, contours, drawingGroup.ClipPath.FillRule);
        }

        if (drawingGroup.ClipPath.Kind == OfficeClipPathKind.Path)
            return canvas.PushClipRectangle(0, 0, 0, 0);

        if (drawingGroup.FrameTransform.HasValue && drawingGroup.FrameTransform.Value.HasTransform) {
            OfficeTransform transform = drawingGroup.FrameTransform.Value.CreateDestinationTransform();
            return canvas.PushClipPolygon(new[] {
                ScalePoint(transform.TransformPoint(new OfficePoint(drawingGroup.X, drawingGroup.Y)), scale),
                ScalePoint(transform.TransformPoint(new OfficePoint(drawingGroup.X + drawingGroup.ClipPath.Width, drawingGroup.Y)), scale),
                ScalePoint(transform.TransformPoint(new OfficePoint(drawingGroup.X + drawingGroup.ClipPath.Width, drawingGroup.Y + drawingGroup.ClipPath.Height)), scale),
                ScalePoint(transform.TransformPoint(new OfficePoint(drawingGroup.X, drawingGroup.Y + drawingGroup.ClipPath.Height)), scale)
            });
        }

        return canvas.PushClipRectangle(
            drawingGroup.X * scale,
            drawingGroup.Y * scale,
            drawingGroup.ClipPath.Width * scale,
            drawingGroup.ClipPath.Height * scale);
    }

    private static OfficePoint ScalePoint(OfficePoint point, double scale) =>
        new OfficePoint(point.X * scale, point.Y * scale);

    private static void RenderShape(OfficeRasterCanvas canvas, OfficeDrawingShape drawingShape, double scale,
        long maximumRasterPixels = long.MaxValue) {
        if (drawingShape.Shape.ClipPath?.Kind == OfficeClipPathKind.Empty) return;
        OfficeBlurredShapeEffect? glow = OfficeBlurredShapeEffect.CreateGlow(drawingShape.Shape);
        if (glow != null) RenderBlurredEffect(canvas, drawingShape, glow, scale, maximumRasterPixels);

        OfficeBlurredShapeEffect? softShadow = OfficeBlurredShapeEffect.CreateShadow(drawingShape.Shape);
        if (softShadow != null) {
            RenderBlurredEffect(canvas, drawingShape, softShadow, scale, maximumRasterPixels);
        } else {
            IReadOnlyList<OfficeDrawingShape> shadowShapes = CreateShadowShapes(drawingShape);
            for (int i = 0; i < shadowShapes.Count; i++) {
                RenderShape(canvas, shadowShapes[i], scale);
            }
        }

        IDisposable? clipScope = PushShapeClip(canvas, drawingShape, scale);
        try {
            RenderShapeGeometry(canvas, drawingShape, scale);
        } finally {
            clipScope?.Dispose();
        }
    }

    private static void RenderShapeGeometry(OfficeRasterCanvas canvas, OfficeDrawingShape drawingShape, double scale) {
        OfficeShape shape = drawingShape.Shape;
        if (HasNonIdentityTransform(shape.Transform)) {
            RenderTransformedShape(canvas, drawingShape, scale);
            return;
        }

        double x = drawingShape.X * scale;
        double y = drawingShape.Y * scale;
        double width = shape.Width * scale;
        double height = shape.Height * scale;
        OfficeColor? fill = ApplyOpacity(shape.FillColor, shape.FillOpacity);
        OfficeColor? stroke = ApplyOpacity(shape.StrokeColor, shape.StrokeOpacity);
        OfficeRadialGradient? radialGradient = shape.FillRadialGradient == null ? null : ApplyOpacity(shape.FillRadialGradient, shape.FillOpacity);
        OfficeLinearGradient? linearGradient = shape.FillGradient == null ? null : ApplyOpacity(shape.FillGradient, shape.FillOpacity);
        OfficeRadialGradient? strokeRadialGradient = shape.StrokeRadialGradient == null ? null : ApplyOpacity(shape.StrokeRadialGradient, shape.StrokeOpacity);
        OfficeLinearGradient? strokeLinearGradient = shape.StrokeGradient == null ? null : ApplyOpacity(shape.StrokeGradient, shape.StrokeOpacity);
        double strokeWidth = shape.StrokeWidth * scale;

        switch (shape.Kind) {
            case OfficeShapeKind.Rectangle:
                if (radialGradient != null) {
                    canvas.FillRadialGradientRectangle(x, y, width, height, radialGradient);
                } else if (linearGradient != null) {
                    canvas.FillLinearGradientRectangle(x, y, width, height, linearGradient);
                } else if (fill.HasValue) {
                    double fillX = x, fillY = y, fillWidth = width, fillHeight = height;
                    canvas.TrySnapRectangle(ref fillX, ref fillY, ref fillWidth, ref fillHeight, shape.CrispEdges);
                    canvas.FillRectangle(fillX, fillY, fillWidth, fillHeight, fill.Value);
                }

                if ((stroke.HasValue || strokeLinearGradient != null || strokeRadialGradient != null) && strokeWidth > 0D) {
                    if (shape.StrokeDashStyle == OfficeStrokeDashStyle.Solid) {
                        DrawGradientOrSolidPolyline(canvas, CreateRectangleContour(x, y, width, height), stroke, strokeLinearGradient, strokeRadialGradient, strokeWidth, shape, close: true);
                    } else {
                        DrawGradientOrSolidPolyline(canvas, CreateRectangleContour(x, y, width, height), stroke, strokeLinearGradient, strokeRadialGradient, strokeWidth, shape, close: true);
                    }
                }

                break;
            case OfficeShapeKind.RoundedRectangle:
                IReadOnlyList<OfficePoint> rounded = OffsetPoints(CreateRoundedRectangleContour(width, height, shape.CornerRadius * scale, 1D), x, y, 1D);
                if (radialGradient != null) canvas.FillRadialGradientPolygon(rounded, radialGradient);
                else if (linearGradient != null) canvas.FillLinearGradientPolygon(rounded, linearGradient);
                else if (fill.HasValue) canvas.FillPolygon(rounded, fill.Value);
                DrawGradientOrSolidPolyline(canvas, rounded, stroke, strokeLinearGradient, strokeRadialGradient, strokeWidth, shape, close: true);
                break;
            case OfficeShapeKind.Ellipse:
                IReadOnlyList<OfficePoint> ellipseFill = OffsetPoints(CreateEllipseContour(width, height, 1D), x, y, 1D);
                if (radialGradient != null) canvas.FillRadialGradientPolygon(ellipseFill, radialGradient);
                else if (linearGradient != null) canvas.FillLinearGradientPolygon(ellipseFill, linearGradient);
                else if (fill.HasValue) canvas.FillPolygon(ellipseFill, fill.Value);
                if ((stroke.HasValue || strokeLinearGradient != null || strokeRadialGradient != null) && strokeWidth > 0D) {
                    if (shape.StrokeDashStyle == OfficeStrokeDashStyle.Solid) {
                        DrawGradientOrSolidPolyline(canvas, OffsetPoints(CreateEllipseContour(width, height, 1D), x, y, 1D), stroke, strokeLinearGradient, strokeRadialGradient, strokeWidth, shape, close: true);
                    } else {
                        DrawGradientOrSolidPolyline(canvas, OffsetPoints(CreateEllipseContour(width, height, 1D), x, y, 1D), stroke, strokeLinearGradient, strokeRadialGradient, strokeWidth, shape, close: true);
                    }
                }

                break;
            case OfficeShapeKind.Line:
                if (strokeWidth > 0D && (stroke.HasValue || strokeLinearGradient != null || strokeRadialGradient != null))
                    RenderLine(canvas, shape, x, y, scale, stroke ?? OfficeColor.Transparent, strokeLinearGradient, strokeRadialGradient, strokeWidth);
                break;
            case OfficeShapeKind.Polygon:
                RenderPolygon(canvas, shape, x, y, scale, fill, linearGradient, radialGradient, stroke, strokeLinearGradient, strokeRadialGradient, strokeWidth);
                break;
            case OfficeShapeKind.Path:
                RenderPath(canvas, shape, x, y, scale, fill, linearGradient, radialGradient, stroke, strokeLinearGradient, strokeRadialGradient, strokeWidth);
                break;
        }
    }

    internal static void RenderRichText(OfficeRasterCanvas canvas, OfficeDrawingRichText text, double scale) {
        OfficeTextPadding scaledPadding = text.Padding.Scale(scale);
        double contentX = (text.X * scale) + scaledPadding.Left;
        double contentY = (text.Y * scale) + scaledPadding.Top;
        double contentWidth = (text.Width * scale) - scaledPadding.Horizontal;
        double contentHeight = (text.Height * scale) - scaledPadding.Vertical;
        if (contentWidth <= 0D || contentHeight <= 0D) {
            return;
        }

        OfficeRichTextBlockLayout layout = OfficeDrawingTextLayout.CreateWithRasterMetrics(
            text, contentWidth, contentHeight, canvas, scale);
        OfficeTextBlockRenderer.DrawRasterRichTextBlock(
            canvas,
            layout,
            contentX,
            contentY,
            contentWidth,
            contentHeight,
            text.Alignment,
            text.VerticalAlignment,
            text.RotationDegrees,
            text.RotationCenterX * scale,
            text.RotationCenterY * scale,
            flipHorizontal: text.FlipHorizontal,
            flipVertical: text.FlipVertical);
    }

    private static IDisposable? PushShapeClip(OfficeRasterCanvas canvas, OfficeDrawingShape drawingShape, double scale) {
        OfficeClipPath? clipPath = drawingShape.Shape.ClipPath;
        if (clipPath == null) {
            return null;
        }

        IDisposable? primary = PushShapePrimaryClip(canvas, drawingShape, clipPath, scale);
        return clipPath.Intersections.Count == 0
            ? primary
            : PushClipIntersections(canvas, clipPath, primary, contour => TransformClipContour(drawingShape, contour, scale));
    }

    private static IDisposable? PushShapePrimaryClip(OfficeRasterCanvas canvas, OfficeDrawingShape drawingShape, OfficeClipPath clipPath, double scale) {
        IReadOnlyList<IReadOnlyList<OfficePoint>> contours = CreateClipContours(drawingShape, clipPath, scale);
        if (contours.Count == 0) {
            return clipPath.Kind is OfficeClipPathKind.Path or OfficeClipPathKind.Empty
                ? canvas.PushClipRectangle(0, 0, 0, 0) : null;
        }

        return contours.Count == 1 && clipPath.Kind != OfficeClipPathKind.Path
            ? PushSingleContourClip(canvas, clipPath.Kind, contours[0])
            : PushClipPolygons(canvas, contours, clipPath.FillRule);
    }

    // Each intersection is a further clip on the stack, so the canvas multiplies their antialiased coverage.
    private static IDisposable PushClipIntersections(OfficeRasterCanvas canvas, OfficeClipPath clipPath, IDisposable? primary,
        Func<IReadOnlyList<OfficePoint>, IReadOnlyList<OfficePoint>> transformContour) {
        var scopes = new List<IDisposable>(clipPath.Intersections.Count + 1);
        if (primary != null) scopes.Add(primary);
        try {
            for (int i = 0; i < clipPath.Intersections.Count; i++) {
                OfficeClipPath intersection = clipPath.Intersections[i];
                IReadOnlyList<IReadOnlyList<OfficePoint>> contours = OfficeClipPathGeometry.CreateContours(intersection, transformContour);
                scopes.Add(contours.Count == 0
                    ? canvas.PushClipRectangle(0, 0, 0, 0)
                    : PushClipPolygons(canvas, contours, intersection.FillRule));
            }
        } catch {
            new ClipScopeStack(scopes).Dispose();
            throw;
        }

        return new ClipScopeStack(scopes);
    }

    private sealed class ClipScopeStack : IDisposable {
        private readonly List<IDisposable> _scopes;

        internal ClipScopeStack(List<IDisposable> scopes) => _scopes = scopes;

        public void Dispose() {
            for (int i = _scopes.Count - 1; i >= 0; i--) _scopes[i].Dispose();
            _scopes.Clear();
        }
    }

    private static IReadOnlyList<IReadOnlyList<OfficePoint>> CreateClipContours(OfficeDrawingShape drawingShape, OfficeClipPath clipPath, double scale) {
        return OfficeClipPathGeometry.CreateContours(clipPath, contour => TransformClipContour(drawingShape, contour, scale));
    }

    private static IReadOnlyList<IReadOnlyList<OfficePoint>> CreateGroupClipContours(OfficeDrawingGroup drawingGroup, double scale) {
        OfficeTransform? transform = drawingGroup.FrameTransform.HasValue && drawingGroup.FrameTransform.Value.HasTransform
            ? drawingGroup.FrameTransform.Value.CreateDestinationTransform()
            : null;
        return OfficeClipPathGeometry.CreateContours(
            drawingGroup.ClipPath,
            contour => TransformGroupClipContour(drawingGroup, contour, scale, transform));
    }

    private static void FillPathContours(OfficeRasterCanvas canvas, IReadOnlyList<IReadOnlyList<OfficePoint>> contours, OfficeColor color, OfficeFillRule fillRule) {
        if (fillRule == OfficeFillRule.NonZero) {
            canvas.FillPolygonsNonZero(contours, color);
        } else {
            canvas.FillPolygonsEvenOdd(contours, color);
        }
    }

    private static IDisposable PushClipPolygons(OfficeRasterCanvas canvas, IReadOnlyList<IReadOnlyList<OfficePoint>> contours, OfficeFillRule fillRule) =>
        fillRule == OfficeFillRule.NonZero
            ? canvas.PushClipPolygonsNonZero(contours)
            : canvas.PushClipPolygonsEvenOdd(contours);

    private static IReadOnlyList<OfficePoint> TransformClipContour(OfficeDrawingShape drawingShape, IReadOnlyList<OfficePoint> contour, double scale) =>
        HasNonIdentityTransform(drawingShape.Shape.Transform)
            ? TransformShapePoints(drawingShape, contour, scale)
            : OffsetPoints(contour, drawingShape.X * scale, drawingShape.Y * scale, scale);

    private static IReadOnlyList<OfficePoint> TransformGroupClipContour(OfficeDrawingGroup drawingGroup, IReadOnlyList<OfficePoint> contour, double scale, OfficeTransform? transform) {
        List<OfficePoint> points = new List<OfficePoint>(contour.Count);
        for (int i = 0; i < contour.Count; i++) {
            OfficePoint point = new OfficePoint(drawingGroup.X + contour[i].X, drawingGroup.Y + contour[i].Y);
            if (transform.HasValue) {
                point = transform.Value.TransformPoint(point);
            }

            points.Add(ScalePoint(point, scale));
        }

        return points;
    }

    private static List<OfficePoint> OffsetPoints(IReadOnlyList<OfficePoint> source, double x, double y, double scale) {
        List<OfficePoint> points = new List<OfficePoint>(source.Count);
        for (int i = 0; i < source.Count; i++) {
            points.Add(new OfficePoint(x + (source[i].X * scale), y + (source[i].Y * scale)));
        }

        return points;
    }

    private static IReadOnlyList<OfficePoint> CreateShapeContour(OfficeShape shape, double pixelsPerUnit = 1D) {
        switch (shape.Kind) {
            case OfficeShapeKind.Ellipse:
                return CreateEllipseContour(shape.Width, shape.Height, pixelsPerUnit);
            case OfficeShapeKind.RoundedRectangle:
                return CreateRoundedRectangleContour(shape.Width, shape.Height, shape.CornerRadius, pixelsPerUnit);
            case OfficeShapeKind.Rectangle:
            default:
                return new[] {
                    new OfficePoint(0D, 0D),
                    new OfficePoint(shape.Width, 0D),
                    new OfficePoint(shape.Width, shape.Height),
                    new OfficePoint(0D, shape.Height)
                };
        }
    }

    private static IReadOnlyList<OfficePoint> CreateEllipseContour(double width, double height, double pixelsPerUnit) {
        return OfficeCurveFlattening.Ellipse(width / 2D, height / 2D, width / 2D, height / 2D, pixelsPerUnit);
    }

    private static IReadOnlyList<OfficePoint> CreateRoundedRectangleContour(double width, double height, double radius, double pixelsPerUnit) =>
        OfficeCurveFlattening.RoundedRectangle(0D, 0D, width, height, radius, radius, pixelsPerUnit);

    private static double GetShapePixelScale(OfficeDrawingShape shape, double scale) {
        return OfficeStrokeGeometry.LocalFlatteningDensity(shape.Shape.Transform ?? OfficeTransform.Identity, scale);
    }
    private static List<OfficePoint> TransformShapePoints(OfficeDrawingShape drawingShape, IReadOnlyList<OfficePoint> points, double scale) {
        List<OfficePoint> transformed = new List<OfficePoint>(points.Count);
        for (int i = 0; i < points.Count; i++) {
            transformed.Add(TransformShapePoint(drawingShape, points[i], scale));
        }

        return transformed;
    }

    private static OfficePoint TransformShapePoint(OfficeDrawingShape drawingShape, OfficePoint point, double scale) {
        OfficePoint local = drawingShape.Shape.Transform.HasValue
            ? drawingShape.Shape.Transform.Value.TransformPoint(point)
            : point;
        return new OfficePoint((drawingShape.X + local.X) * scale, (drawingShape.Y + local.Y) * scale);
    }

    private static bool HasNonIdentityTransform(OfficeTransform? transform) =>
        transform.HasValue && transform.Value != OfficeTransform.Identity;

    private static OfficeColor? ApplyOpacity(OfficeColor? color, double? opacity) {
        if (!color.HasValue) return null;
        if (!opacity.HasValue) return color;
        double clamped = opacity.Value < 0D ? 0D : opacity.Value > 1D ? 1D : opacity.Value;
        return OfficeColor.FromRgba(color.Value.R, color.Value.G, color.Value.B, (byte)Math.Round(color.Value.A * clamped));
    }

    private static OfficeColor? ApplyOpacity(OfficeColor color, double? opacity) =>
        ApplyOpacity((OfficeColor?)color, opacity);

    private static OfficeLinearGradient ApplyOpacity(OfficeLinearGradient gradient, double? opacity) {
        if (!opacity.HasValue) {
            return gradient;
        }

        var stops = new List<OfficeGradientStop>(gradient.Stops.Count);
        for (int i = 0; i < gradient.Stops.Count; i++) {
            OfficeGradientStop stop = gradient.Stops[i];
            stops.Add(new OfficeGradientStop(
                stop.Offset,
                ApplyOpacity(stop.Color, opacity) ?? stop.Color));
        }

        return OfficeLinearGradient.CreateImported(
            gradient.StartX,
            gradient.StartY,
            gradient.EndX,
            gradient.EndY,
            stops).WithColorInterpolation(gradient.ColorInterpolation).WithSeparateAlphaInterpolation(gradient.InterpolateAlphaSeparately);
    }

    private static OfficeRadialGradient ApplyOpacity(OfficeRadialGradient gradient, double? opacity) {
        if (!opacity.HasValue) {
            return gradient;
        }

        var stops = new List<OfficeGradientStop>(gradient.Stops.Count);
        for (int i = 0; i < gradient.Stops.Count; i++) {
            OfficeGradientStop stop = gradient.Stops[i];
            stops.Add(new OfficeGradientStop(
                stop.Offset,
                ApplyOpacity(stop.Color, opacity) ?? stop.Color));
        }

        return gradient.WithStops(stops);
    }

    // Draws the effect silhouette once, blurred, instead of a stack of translucent copies.
    private static void RenderBlurredEffect(OfficeRasterCanvas canvas, OfficeDrawingShape drawingShape, OfficeBlurredShapeEffect effect,
        double scale, long maximumRasterPixels) {
        double transformScale = OfficeBlurredShapeEffect.GetAxisScale(effect.Transform);
        if (!(transformScale > 0D)) return;
        double deviceDensity = scale * Math.Max(canvas.CoordinateScaleX, canvas.CoordinateScaleY) * transformScale;
        // The effect surface counts against the render's pixel budget like any other intermediate surface.
        double density = effect.ChoosePixelsPerUnit(deviceDensity, Math.Min(OfficeBlurredShapeEffect.MaxRasterPixels, maximumRasterPixels));
        OfficeTransform pixelTransform = effect.CreateImageTransform(density, drawingShape.X, drawingShape.Y)
            .Then(OfficeTransform.Scale(scale, scale));
        if (!canvas.IntersectsVisibleSurface(pixelTransform, Math.Ceiling(effect.LocalWidth * density),
                Math.Ceiling(effect.LocalHeight * density))) return;
        long surfacePixels = effect.GetPixelCount(density);
        canvas.ChargeIntermediateSurfacePixels(surfacePixels, maximumRasterPixels);
        IDisposable? clipScope = null;
        try {
            OfficeRasterImage image = effect.Render(density, canvas.CancellationToken);
            if (effect.ClipPath != null) {
                OfficeShape clipCarrier = effect.Silhouette.Clone();
                clipCarrier.Transform = effect.Transform;
                clipCarrier.ClipPath = effect.ClipPath;
                clipScope = PushShapeClip(canvas, new OfficeDrawingShape(clipCarrier,
                    drawingShape.X + effect.OffsetX, drawingShape.Y + effect.OffsetY), scale);
            }
            canvas.DrawAffineImage(image, pixelTransform, effect.Opacity, OfficeBlendMode.Normal, interpolate: true);
        } finally {
            clipScope?.Dispose();
            canvas.TransformedTextBudget.ReleaseIntermediateSurfacePixels(surfacePixels);
        }
    }

    private static IReadOnlyList<OfficeDrawingShape> CreateShadowShapes(OfficeDrawingShape drawingShape) {
        OfficeShape shape = OfficeShadowLayerPlanner.ApplySpread(drawingShape.Shape);
        if (!ReferenceEquals(shape, drawingShape.Shape)) drawingShape = new OfficeDrawingShape(shape, drawingShape.X, drawingShape.Y);
        IReadOnlyList<OfficeShadowLayer> layers = CreateShadowLayers(shape);
        var shadowShapes = new List<OfficeDrawingShape>(layers.Count);
        for (int index = 0; index < layers.Count; index++) {
            shadowShapes.Add(CreateShadowShape(drawingShape, shape.Shadow!, layers[index]));
        }
        return shadowShapes;
    }

    // Importers measure the same emitted layers without cloning path geometry.
    internal static IReadOnlyList<OfficeShadowLayer> CreateShadowLayers(OfficeShape shape) {
        OfficeShadow? shadow = shape.Shadow;
        if (shadow == null || shadow.Opacity <= 0D || shadow.Color.A == 0) {
            return Array.Empty<OfficeShadowLayer>();
        }

        bool hasStroke = shape.Kind == OfficeShapeKind.Line ||
            (shape.StrokeWidth > 0D &&
                (shape.StrokeRadialGradient != null ||
                 shape.StrokeGradient != null ||
                 (shape.StrokeColor.HasValue && shape.StrokeColor.Value.A > 0)));
        bool hasFill = shape.Kind != OfficeShapeKind.Line &&
            (shape.FillRadialGradient != null || shape.FillGradient != null || (shape.FillColor.HasValue && shape.FillColor.Value.A > 0));
        double baseStrokeWidth = Math.Max(0D, shape.StrokeWidth);
        return OfficeShadowLayerPlanner.Create(
            shadow.Opacity,
            shadow.BlurRadius,
            baseStrokeWidth,
            hasFill,
            hasStroke,
            OfficeShadowLayerPlanner.CanExpand(shape),
            Math.Min(shape.Width, shape.Height));
    }

    private static OfficeDrawingShape CreateShadowShape(OfficeDrawingShape drawingShape, OfficeShadow shadow, OfficeShadowLayer layer) {
        OfficeShape shape = drawingShape.Shape;
        OfficeShape shadowShape = Math.Abs(layer.Expansion) > 0.000000001D
            ? OfficeShadowLayerPlanner.CreateExpandedShape(shape, layer.Expansion)
            : shape.Clone();
        shadowShape.Shadow = null;
        shadowShape.Glow = null;
        shadowShape.FillGradient = null;
        shadowShape.FillRadialGradient = null;
        shadowShape.FillColor = layer.HasFill || !layer.HasStroke ? shadow.Color : null;
        shadowShape.FillOpacity = layer.Opacity;
        shadowShape.StrokeColor = layer.HasStroke ? shadow.Color : null;
        shadowShape.StrokeGradient = null;
        shadowShape.StrokeRadialGradient = null;
        shadowShape.StrokeWidth = layer.StrokeWidth;
        shadowShape.StrokeDashStyle = OfficeStrokeDashStyle.Solid;
        shadowShape.StrokeStartMarker = null;
        shadowShape.StrokeEndMarker = null;
        shadowShape.StrokeOpacity = layer.Opacity;

        return CreateOffsetEffectShape(
            shadowShape,
            drawingShape.X + shadow.OffsetX - layer.Expansion,
            drawingShape.Y + shadow.OffsetY - layer.Expansion);
    }

    private static OfficeDrawingShape CreateOffsetEffectShape(OfficeShape shape, double x, double y) {
        double clampedX = Math.Max(0D, x);
        double clampedY = Math.Max(0D, y);
        double offsetX = x - clampedX;
        double offsetY = y - clampedY;
        if (offsetX != 0D || offsetY != 0D) {
            shape = shape.Clone();
            OfficeTransform offsetTransform = OfficeTransform.Translate(offsetX, offsetY);
            shape.Transform = shape.Transform.HasValue ? offsetTransform.Then(shape.Transform.Value) : offsetTransform;
        }

        return new OfficeDrawingShape(shape, clampedX, clampedY);
    }
}
