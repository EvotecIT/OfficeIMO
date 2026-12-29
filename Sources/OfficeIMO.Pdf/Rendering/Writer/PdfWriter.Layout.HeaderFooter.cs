using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private const double HeaderFooterInlineGap = 4D;

    private static PageImage CreatePageImage(ImageBlock block, PdfImageStyle style, double targetX, double targetBottomY) =>
        CreatePageImage(block, style, targetX, targetBottomY, block.Width, block.Height);

    private static PageImage CreatePageImage(ImageBlock block, PdfImageStyle style, double targetX, double targetBottomY, double targetWidth, double targetHeight) {
        OfficeClipPath? clipPath = style.ClipPath?.Scale(targetWidth / block.Width, targetHeight / block.Height);
        OfficeImageSourceCrop crop = style.Crop;
        OfficeImageRenderPlan renderPlan = OfficeImageRenderPlan.CreateBottomLeft(
            block.Info.Width,
            block.Info.Height,
            targetX,
            targetBottomY,
            targetWidth,
            targetHeight,
            style.Fit,
            crop);
        if (renderPlan.RequiresTargetClip && clipPath == null) {
            clipPath = OfficeClipPath.Rectangle(targetWidth, targetHeight);
        }

        return new PageImage {
            Source = block,
            Info = block.Info,
            PreparedStream = block.PreparedStream,
            SvgDrawing = block.SvgDrawing,
            X = renderPlan.ImagePlacement.X,
            Y = renderPlan.ImagePlacement.Y,
            W = renderPlan.ImagePlacement.Width,
            H = renderPlan.ImagePlacement.Height,
            ClipPath = clipPath,
            ClipX = targetX,
            ClipY = targetBottomY,
            ClipHeight = targetHeight,
            SourceCrop = crop,
            Outline = style.Outline,
            ShadowNeedsOpaquePicture = style.ShadowNeedsOpaquePicture,
            RotationAngle = style.Rotation,
            HorizontalFlip = style.HorizontalFlip,
            VerticalFlip = style.VerticalFlip,
            RotationCenterX = targetX + targetWidth / 2D,
            RotationCenterY = targetBottomY + targetHeight / 2D,
            AlternativeText = style.AltText
        };
    }

    private static void GetImageAnnotationBounds(PageImage pageImage, out double x1, out double y1, out double x2, out double y2) {
        // Use the same destination transform and source-space crop as the image draw.
        // Its explicit/fit clip is applied in page coordinates before that transform.
        OfficeTransform transform = new OfficeImageProjection(
            new OfficeImagePlacement(pageImage.X, pageImage.Y, pageImage.W, pageImage.H),
            rotationDegrees: pageImage.RotationAngle,
            rotationCenterX: pageImage.RotationCenterX,
            rotationCenterY: pageImage.RotationCenterY,
            flipHorizontal: pageImage.HorizontalFlip,
            flipVertical: pageImage.VerticalFlip).CreateUnitSquareTransform();
        OfficeImageSourceCrop crop = pageImage.SourceCrop;
        (x1, y1, x2, y2) = transform.TransformRectangleBounds(
            crop.Left, crop.Bottom,
            1D - crop.Left - crop.Right,
            1D - crop.Bottom - crop.Top);
        if (pageImage.ClipPath != null) {
            x1 = Math.Max(x1, pageImage.ClipX);
            x2 = Math.Min(x2, pageImage.ClipX + pageImage.ClipPath.Width);
            y1 = Math.Max(y1, pageImage.ClipY + pageImage.ClipHeight - pageImage.ClipPath.Height);
            y2 = Math.Min(y2, pageImage.ClipY + pageImage.ClipHeight);
            x2 = Math.Max(x1, x2);
            y2 = Math.Max(y1, y2);
        }
    }

    private static void AddHeaderFooterImages(
        LayoutResult.Page page,
        PdfCreateOptions options,
        int variantPageNumber,
        int pageNumber,
        int totalPages,
        int documentPages) {
        ValidateHeaderFooterGroupLayouts(options, variantPageNumber, pageNumber, totalPages, documentPages, isHeader: true);
        ValidateHeaderFooterGroupLayouts(options, variantPageNumber, pageNumber, totalPages, documentPages, isHeader: false);
        AddHeaderFooterImages(
            page,
            options,
            options.GetHeaderImagesForPage(variantPageNumber),
            variantPageNumber,
            pageNumber,
            totalPages,
            documentPages,
            isHeader: true);
        AddHeaderFooterImages(
            page,
            options,
            options.GetFooterImagesForPage(variantPageNumber),
            variantPageNumber,
            pageNumber,
            totalPages,
            documentPages,
            isHeader: false);
    }

    private static void AddHeaderFooterImages(
        LayoutResult.Page page,
        PdfCreateOptions options,
        System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images,
        int variantPageNumber,
        int pageNumber,
        int totalPages,
        int documentPages,
        bool isHeader) {
        var consumedWidths = new System.Collections.Generic.Dictionary<OfficeAlignment, double>();
        foreach (PdfHeaderFooterImage image in images) {
            double textWidth = MeasureHeaderFooterTextWidth(
                options,
                variantPageNumber,
                pageNumber,
                totalPages,
                documentPages,
                image.Alignment,
                isHeader);
            double imagesWidth = MeasureHeaderFooterImagesWidth(images, image.Alignment);
            System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape> shapes = isHeader
                ? options.GetHeaderShapesForPage(variantPageNumber)
                : options.GetFooterShapesForPage(variantPageNumber);
            double shapesWidth = MeasureHeaderFooterShapesWidth(shapes, image.Alignment);
            double groupWidth = CombineHeaderFooterInlineWidths(CombineHeaderFooterTextAndImages(images, image.Alignment, textWidth, imagesWidth), shapesWidth);
            double groupX = AlignHeaderFooterGroup(options, groupWidth, image.Alignment);
            double consumedWidth = consumedWidths.TryGetValue(image.Alignment, out double value) ? value : 0D;
            double imageX = groupX + GetHeaderFooterImagesOffset(images, image.Alignment, textWidth) + consumedWidth;

            AddHeaderFooterImage(page, options, image, imageX, isHeader);
            consumedWidths[image.Alignment] = consumedWidth + image.Width.ToPoints() + HeaderFooterInlineGap;
        }
    }

    private static void AddHeaderFooterImage(LayoutResult.Page page, PdfCreateOptions options, PdfHeaderFooterImage image, double x, bool isHeader) {
        string source = isHeader ? "Header" : "Footer";
        double y = isHeader
            ? options.PageHeight.ToPoints() - options.MarginTop.ToPoints() + options.HeaderOffsetY.ToPoints() - (image.RestsOnHeaderBaseline ? 0D : image.Height.ToPoints())
            : options.MarginBottom.ToPoints() - options.FooterOffsetY.ToPoints();
        ImageBlock block = image.ToImageBlock();
        PdfImageStyle style = block.Style ?? new PdfImageStyle();
        PageImage pageImage = CreatePageImage(block, style, x, y);
        GetImageAnnotationBounds(pageImage, out double visibleX1, out double visibleY1, out double visibleX2, out double visibleY2);
        ReportHeaderFooterBounds(
            options,
            source,
            "image",
            visibleX1,
            visibleY1,
            visibleX2 - visibleX1,
            visibleY2 - visibleY1);
        pageImage.IsBackgroundDecoration = string.IsNullOrWhiteSpace(pageImage.AlternativeText);
        page.Images.Add(pageImage);
    }

    private static double MeasureHeaderFooterImagesWidth(System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images, OfficeAlignment alignment) {
        double width = 0D;
        int count = 0;
        foreach (PdfHeaderFooterImage image in images) {
            if (image.Alignment != alignment) {
                continue;
            }

            width += image.Width.ToPoints();
            count++;
        }

        return width + Math.Max(0, count - 1) * HeaderFooterInlineGap;
    }

    private static bool ImagesPrecedeText(System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images, OfficeAlignment alignment) {
        foreach (PdfHeaderFooterImage image in images) {
            if (image.Alignment == alignment && image.PrecedesText) return true;
        }
        return false;
    }

    /// <summary>Where a zone's text starts within its group.</summary>
    private static double GetHeaderFooterTextOffset(System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images, OfficeAlignment alignment) =>
        ImagesPrecedeText(images, alignment) ? MeasureHeaderFooterImagesWidth(images, alignment) : 0D;

    /// <summary>Width of a zone's text and images. Text follows a leading image directly; otherwise a gap separates them.</summary>
    private static double CombineHeaderFooterTextAndImages(System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images, OfficeAlignment alignment, double textWidth, double imagesWidth) =>
        ImagesPrecedeText(images, alignment) ? textWidth + imagesWidth : CombineHeaderFooterInlineWidths(textWidth, imagesWidth);

    /// <summary>Where a zone's images start within its group.</summary>
    private static double GetHeaderFooterImagesOffset(System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images, OfficeAlignment alignment, double textWidth) =>
        textWidth > 0D && !ImagesPrecedeText(images, alignment) ? textWidth + HeaderFooterInlineGap : 0D;

    private static double MeasureHeaderFooterShapesWidth(System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape> shapes, OfficeAlignment alignment) {
        double width = 0D;
        int count = 0;
        foreach (PdfHeaderFooterShape shape in shapes) {
            if (shape.Alignment != alignment) {
                continue;
            }

            width += shape.Width.ToPoints();
            count++;
        }

        return width + Math.Max(0, count - 1) * HeaderFooterInlineGap;
    }

    private static double CombineHeaderFooterInlineWidths(params double[] widths) {
        double width = 0D;
        int groups = 0;
        for (int i = 0; i < widths.Length; i++) {
            if (widths[i] <= 0D) {
                continue;
            }

            width += widths[i];
            groups++;
        }

        return width + Math.Max(0, groups - 1) * HeaderFooterInlineGap;
    }

    private static double AlignHeaderFooterGroup(PdfCreateOptions options, double groupWidth, OfficeAlignment alignment) {
        double contentLeft = options.MarginLeft.ToPoints();
        double contentWidth = options.PageWidth.ToPoints() - options.MarginLeft.ToPoints() - options.MarginRight.ToPoints();
        return GetHeaderFooterAlignedObjectX(contentLeft, contentWidth, groupWidth, alignment);
    }

    private static string BuildHeaderFooterShapes(
        RunningShapePaintCache paintCache,
        LayoutResult.Page page,
        PdfCreateOptions options,
        int variantPageNumber,
        int pageNumber,
        int totalPages,
        int documentPages) {
        var sb = new StringBuilder();
        AddHeaderFooterShapes(
            paintCache,
            sb,
            page,
            options,
            options.GetHeaderShapesForPage(variantPageNumber),
            variantPageNumber,
            pageNumber,
            totalPages,
            documentPages,
            isHeader: true);
        AddHeaderFooterShapes(
            paintCache,
            sb,
            page,
            options,
            options.GetFooterShapesForPage(variantPageNumber),
            variantPageNumber,
            pageNumber,
            totalPages,
            documentPages,
            isHeader: false);

        return sb.ToString();
    }

    private static void AddHeaderFooterShapes(
        RunningShapePaintCache paintCache,
        StringBuilder sb,
        LayoutResult.Page page,
        PdfCreateOptions options,
        System.Collections.Generic.IReadOnlyList<PdfHeaderFooterShape> shapes,
        int variantPageNumber,
        int pageNumber,
        int totalPages,
        int documentPages,
        bool isHeader) {
        var consumedWidths = new System.Collections.Generic.Dictionary<OfficeAlignment, double>();
        System.Collections.Generic.IReadOnlyList<PdfHeaderFooterImage> images = isHeader
            ? options.GetHeaderImagesForPage(variantPageNumber)
            : options.GetFooterImagesForPage(variantPageNumber);
        foreach (PdfHeaderFooterShape shape in shapes) {
            double textWidth = MeasureHeaderFooterTextWidth(
                options,
                variantPageNumber,
                pageNumber,
                totalPages,
                documentPages,
                shape.Alignment,
                isHeader);
            double imagesWidth = MeasureHeaderFooterImagesWidth(images, shape.Alignment);
            double shapesWidth = MeasureHeaderFooterShapesWidth(shapes, shape.Alignment);
            double leadingWidth = CombineHeaderFooterTextAndImages(images, shape.Alignment, textWidth, imagesWidth);
            double groupWidth = CombineHeaderFooterInlineWidths(leadingWidth, shapesWidth);
            double groupX = AlignHeaderFooterGroup(options, groupWidth, shape.Alignment);
            double consumedWidth = consumedWidths.TryGetValue(shape.Alignment, out double value) ? value : 0D;
            double shapeX = groupX +
                (leadingWidth > 0D ? leadingWidth + HeaderFooterInlineGap : 0D) +
                consumedWidth;

            AddHeaderFooterShape(paintCache, sb, page, options, shape, shapeX, isHeader);
            consumedWidths[shape.Alignment] = consumedWidth + shape.Width.ToPoints() + HeaderFooterInlineGap;
        }
    }

    private static void AddHeaderFooterShape(
        RunningShapePaintCache paintCache,
        StringBuilder sb,
        LayoutResult.Page page,
        PdfCreateOptions options,
        PdfHeaderFooterShape headerFooterShape,
        double x,
        bool isHeader) {
        ShapeBlock block = headerFooterShape.ToShapeBlock();
        PdfDrawingStyle style = block.Style ?? new PdfDrawingStyle();
        PdfDocument.ValidateDrawingStyle(style, isHeader ? "Header shape" : "Footer shape");

        string source = isHeader ? "Header" : "Footer";
        double bottomY = isHeader
            ? options.PageHeight.ToPoints() - options.MarginTop.ToPoints() + options.HeaderOffsetY.ToPoints() - block.Shape.Height
            : options.MarginBottom.ToPoints() - options.FooterOffsetY.ToPoints();
        RunningShapePaint paint = paintCache.Get(headerFooterShape, block.Shape);
        foreach (string message in paint.UnmeasuredMessages)
            options.AddUnassessedLayoutWarning("header-footer-paint-bounds-unmeasured", source,
                message.Replace("Running shape", source));
        foreach (RunningPaintBounds bounds in paint.Bounds)
            ReportHeaderFooterBounds(options, source, bounds.Kind,
                x + bounds.X, bottomY + bounds.Y, bounds.Width, bounds.Height);

        DrawHeaderFooterShapeGeometryAt(sb, page, block.Shape, x, bottomY);
    }

    private static bool TryGetHeaderFooterShapeBounds(
        OfficeShape shape,
        double x,
        double bottomY,
        PdfCreateOptions? options,
        string source,
        out double boundsX,
        out double boundsY,
        out double boundsWidth,
        out double boundsHeight) {
        boundsX = boundsY = boundsWidth = boundsHeight = 0D;
        if (shape.ClipPath?.Kind == OfficeClipPathKind.Empty) return false;
        bool hasBounds = false;
        if (TryGetShapePaintBounds(shape, x, bottomY, options, source, "shape",
                out double baseX, out double baseY, out double baseWidth, out double baseHeight)) {
            IncludeShapeBounds(baseX, baseY, baseWidth, baseHeight,
                ref hasBounds, ref boundsX, ref boundsY, ref boundsWidth, ref boundsHeight);
        }

        // The grown shape keeps the top-left corner of the original, not its bottom edge.
        double shapeHeight = shape.Height;
        shape = OfficeShadowLayerPlanner.ApplySpread(shape);
        bottomY += shapeHeight - shape.Height;
        OfficeShadow? shadow = PdfThemeColors.WithLiteralEffects(shape).Shadow;
        if (shadow == null || shadow.Opacity <= 0D || shadow.Color.A == 0) {
            return hasBounds;
        }

        double coreOpacity = shadow.Opacity * shadow.Color.A / 255D;
        ResolveShadowGeometry(shape, out bool shadowHasFill, out bool shadowHasStroke);
        IReadOnlyList<OfficeShadowLayer> layers = OfficeShadowLayerPlanner.Create(
            coreOpacity,
            shadow.BlurRadius,
            shape.StrokeWidth,
            shadowHasFill,
            shadowHasStroke,
            OfficeShadowLayerPlanner.CanExpand(shape),
            Math.Min(shape.Width, shape.Height));
        double shadowX = x + shadow.OffsetX;
        double shadowBottomY = bottomY - shadow.OffsetY;
        for (int index = 0; index < layers.Count; index++) {
            OfficeShadowLayer layer = layers[index];
            OfficeShape layerShape = Math.Abs(layer.Expansion) > 0.000000001D
                ? OfficeShadowLayerPlanner.CreateExpandedShape(shape, layer.Expansion)
                : shape;
            GetHeaderFooterShapeLayerBounds(
                layerShape,
                shadowX - layer.Expansion,
                shadowBottomY - layer.Expansion,
                layer.HasStroke ? layer.StrokeWidth : 0D,
                out double layerX,
                out double layerY,
                out double layerWidth,
                out double layerHeight);
            IncludeShapeBounds(
                layerX,
                layerY,
                layerWidth,
                layerHeight,
                ref hasBounds,
                ref boundsX,
                ref boundsY,
                ref boundsWidth,
                ref boundsHeight);
        }

        return hasBounds;
    }

    private static void IncludeShapeBounds(
        double x,
        double y,
        double width,
        double height,
        ref bool hasBounds,
        ref double boundsX,
        ref double boundsY,
        ref double boundsWidth,
        ref double boundsHeight) {
        if (!hasBounds) {
            boundsX = x;
            boundsY = y;
            boundsWidth = width;
            boundsHeight = height;
            hasBounds = true;
            return;
        }

        double right = System.Math.Max(boundsX + boundsWidth, x + width);
        double top = System.Math.Max(boundsY + boundsHeight, y + height);
        boundsX = System.Math.Min(boundsX, x);
        boundsY = System.Math.Min(boundsY, y);
        boundsWidth = right - boundsX;
        boundsHeight = top - boundsY;
    }

    private static void GetHeaderFooterShapeLayerBounds(
        OfficeShape shape,
        double x,
        double bottomY,
        double strokeWidth,
        out double boundsX,
        out double boundsY,
        out double boundsWidth,
        out double boundsHeight) {
        double strokeExpansionFactor = UsesPdfMiterJoinEnvelope(shape)
            ? (shape.Transform.HasValue || RequiresExactStrokeWriter(shape) ? shape.StrokeMiterLimit : 10D) : 1D;
        if (!shape.Transform.HasValue) {
            double strokeExpansion = strokeWidth * 0.5D * strokeExpansionFactor;
            boundsX = x - strokeExpansion;
            boundsY = bottomY - strokeExpansion;
            boundsWidth = shape.Width + (strokeExpansion * 2D);
            boundsHeight = shape.Height + (strokeExpansion * 2D);
            return;
        }

        OfficeTransform transform = shape.Transform.Value;
        (double left, double top, double right, double bottom) = transform.TransformRectangleBounds(0D, 0D, shape.Width, shape.Height);
        double halfStroke = strokeWidth * 0.5D * strokeExpansionFactor;
        double strokeExpansionX = halfStroke * System.Math.Sqrt((transform.M11 * transform.M11) + (transform.M21 * transform.M21));
        double strokeExpansionY = halfStroke * System.Math.Sqrt((transform.M12 * transform.M12) + (transform.M22 * transform.M22));
        boundsX = x + left - strokeExpansionX;
        boundsY = bottomY + shape.Height - bottom - strokeExpansionY;
        boundsWidth = right - left + (strokeExpansionX * 2D);
        boundsHeight = bottom - top + (strokeExpansionY * 2D);
    }

    private static bool UsesPdfMiterJoinEnvelope(OfficeShape shape) =>
        (shape.Kind == OfficeShapeKind.Polygon || shape.Kind == OfficeShapeKind.Path)
        && (!shape.StrokeLineJoin.HasValue || shape.StrokeLineJoin.Value == OfficeStrokeLineJoin.Miter);

    private static void ReportHeaderFooterBounds(
        PdfCreateOptions options,
        string source,
        string contentKind,
        double x,
        double? y,
        double width,
        double? height) {
        const double tolerance = 0.001D;
        bool outsideVerticalBounds = y.HasValue && height.HasValue &&
            (y.Value < -tolerance || y.Value + height.Value > options.PageHeight.ToPoints() + tolerance);
        if (x < -tolerance || x + width > options.PageWidth.ToPoints() + tolerance || outsideVerticalBounds) {
            options.AddLayoutDiagnostic(
                "header-footer-page-bounds-clipped",
                source,
                source + " " + contentKind + " extends beyond the physical page bounds and may be clipped by the PDF page.",
                PdfLayoutDiagnosticKind.ClippedContent,
                x: x,
                y: y,
                width: width,
                height: height);
        }
    }

    private static double GetHeaderFooterAlignedObjectX(double containerX, double containerWidth, double objectWidth, OfficeAlignment alignment) {
        if (alignment == OfficeAlignment.Center) return containerX + ((containerWidth - objectWidth) / 2);
        if (alignment == OfficeAlignment.Right) return containerX + containerWidth - objectWidth;
        return containerX;
    }

    private static global::OfficeIMO.OfficeColor? ToHeaderFooterPdfColor(OfficeColor? color) =>
        color.HasValue && PdfThemeColors.Literal(color.Value) is { A: > 0 } paint ? paint : null;

    private static string? EnsureHeaderFooterGraphicsState(LayoutResult.Page page, double fillOpacity, double strokeOpacity) {
        if (fillOpacity >= 1D && strokeOpacity >= 1D) {
            return null;
        }

        for (int i = 0; i < page.GraphicsStates.Count; i++) {
            var existing = page.GraphicsStates[i];
            if (existing.FillOpacity.Equals(fillOpacity) &&
                existing.StrokeOpacity.Equals(strokeOpacity) &&
                existing.BlendMode == OfficeBlendMode.Normal) {
                return existing.Name;
            }
        }

        string name = "GS" + (page.GraphicsStates.Count + 1).ToString(CultureInfo.InvariantCulture);
        page.GraphicsStates.Add(new PageGraphicsState {
            Name = name,
            FillOpacity = fillOpacity,
            StrokeOpacity = strokeOpacity
        });
        return name;
    }

    private static string? EnsureHeaderFooterOpacityState(LayoutResult.Page page, OfficeShape shape) {
        var opacity = ResolveShapePaintOpacity(shape);
        return EnsureHeaderFooterGraphicsState(page, opacity.Fill, opacity.Stroke);
    }

    private static void DrawHeaderFooterShapeShadowAt(StringBuilder sb, LayoutResult.Page page, OfficeShape shape, double xShape, double bottomY) {
        // The grown shape keeps the top-left corner of the original, not its bottom edge.
        double shapeHeight = shape.Height;
        shape = OfficeShadowLayerPlanner.ApplySpread(shape);
        bottomY += shapeHeight - shape.Height;
        var shadow = shape.Shadow;
        if (shadow == null || shadow.Opacity <= 0D || shadow.Color.A == 0) return;
        double coreOpacity = shadow.Opacity * shadow.Color.A / 255D;
        global::OfficeIMO.OfficeColor shadowColor = global::OfficeIMO.OfficeColor.FromRgb(shadow.Color.R, shadow.Color.G, shadow.Color.B);
        double shadowX = xShape + shadow.OffsetX;
        double shadowBottomY = bottomY - shadow.OffsetY;
        ResolveShadowGeometry(shape, out bool hasFill, out bool hasStroke);
        IReadOnlyList<OfficeShadowLayer> layers = OfficeShadowLayerPlanner.Create(
            coreOpacity,
            shadow.BlurRadius,
            shape.StrokeWidth,
            hasFill,
            hasStroke,
            OfficeShadowLayerPlanner.CanExpand(shape),
            Math.Min(shape.Width, shape.Height));
        for (int index = 0; index < layers.Count; index++) {
            OfficeShadowLayer layer = layers[index];
            OfficeShape layerShape = Math.Abs(layer.Expansion) > 0.000000001D
                ? OfficeShadowLayerPlanner.CreateExpandedShape(shape, layer.Expansion)
                : shape;
            DrawHeaderFooterShapeShadowLayer(
                sb,
                page,
                layerShape,
                shadowColor,
                shadowX - layer.Expansion,
                shadowBottomY - layer.Expansion,
                layer.StrokeWidth,
                layer.Opacity,
                layer.HasFill,
                layer.HasStroke);
        }
    }

    private static void DrawHeaderFooterShapeShadowLayer(
        StringBuilder sb,
        LayoutResult.Page page,
        OfficeShape shape,
        global::OfficeIMO.OfficeColor color,
        double x,
        double bottomY,
        double strokeWidth,
        double opacity,
        bool hasFill,
        bool hasStroke) {
        var content = new ContentStreamBuilder(sb).SaveState();
        string? graphicsState = EnsureHeaderFooterGraphicsState(page, opacity, opacity);
        if (graphicsState != null) content.GraphicsState(graphicsState);
        DrawShapeShadowLayer(sb, shape, color, x, bottomY, strokeWidth, hasFill, hasStroke);
        content.RestoreState();
    }

    private static void DrawHeaderFooterShapeGeometryAt(StringBuilder sb, LayoutResult.Page page, OfficeShape shape, double xShape, double bottomY) {
        if (shape.ClipPath?.Kind == OfficeClipPathKind.Empty) return;

        shape = PdfThemeColors.WithLiteralEffects(shape);
        DrawHeaderFooterShapeShadowAt(sb, page, shape, xShape, bottomY);

        if (shape.StrokeWidth > 0D && (shape.StrokeGradient != null || shape.StrokeRadialGradient != null)) {
            OfficeShape fill = shape.Clone();
            fill.StrokeColor = null;
            fill.StrokeGradient = null;
            fill.StrokeRadialGradient = null;
            fill.StrokeWidth = 0D;
            fill.Shadow = null;
            DrawHeaderFooterShapeGeometryAt(sb, page, fill, xShape, bottomY);
            OfficeShape? stroke = CreateGradientStrokeShape(shape);
            if (stroke != null) DrawHeaderFooterShapeGeometryAt(sb, page, stroke, xShape, bottomY);
            DrawHeaderFooterShapeMarkersAt(sb, page, shape, xShape, bottomY);
            return;
        }

        OfficeShape marked = shape;
        shape = OfficeLineMarkerGeometry.TrimLine(shape, out OfficeShape? markedFill);
        if (markedFill != null) DrawHeaderFooterShapeGeometryAt(sb, page, markedFill, xShape, bottomY);
        string? opacityState = EnsureHeaderFooterOpacityState(page, shape);
        if (opacityState != null) {
            new ContentStreamBuilder(sb)
                .SaveState()
                .GraphicsState(opacityState);
        }

        if (shape.Transform.HasValue || RequiresExactStrokeWriter(shape)) {
            OfficeShape renderShape = shape;
            if (!renderShape.Transform.HasValue) {
                renderShape = shape.Clone();
                renderShape.Transform = OfficeTransform.Identity;
            }
            string? shadingName = EnsureShapeFillGradient(page.Shadings, renderShape, xShape, bottomY, localCoordinates: true);
            DrawTransformedShape(sb, renderShape, shadingName == null ? ToHeaderFooterPdfColor(renderShape.FillColor) : null, ToHeaderFooterPdfColor(renderShape.StrokeColor), shadingName, xShape, bottomY);
        } else {
            if (shape.ClipPath != null) {
                new ContentStreamBuilder(sb)
                    .SaveState();
                AppendClipPath(sb, shape.ClipPath, xShape, bottomY, shape.Height);
            }

            string? shadingName = EnsureShapeFillGradient(page.Shadings, shape, xShape, bottomY, localCoordinates: false);
            if (shadingName != null) {
                DrawGradientShape(sb, shape, shadingName, xShape, bottomY);
            }

            global::OfficeIMO.OfficeColor? fillColor = shadingName == null ? ToHeaderFooterPdfColor(shape.FillColor) : null;
            if (shape.Kind == OfficeShapeKind.Line) {
                DrawLine(sb, ToHeaderFooterPdfColor(shape.StrokeColor), shape.StrokeWidth, shape.StrokeDashStyle, shape.StrokeLineCap, shape.StrokeLineJoin, shape.Points, xShape, bottomY, shape.Height);
            } else if (shape.Kind == OfficeShapeKind.RoundedRectangle) {
                DrawRoundedRectangle(sb, fillColor, ToHeaderFooterPdfColor(shape.StrokeColor), shape.StrokeWidth, shape.StrokeDashStyle, shape.StrokeLineCap, shape.StrokeLineJoin, xShape, bottomY, shape.Width, shape.Height, shape.CornerRadius);
            } else if (shape.Kind == OfficeShapeKind.Rectangle) {
                DrawRectangle(sb, fillColor, ToHeaderFooterPdfColor(shape.StrokeColor), shape.StrokeWidth, shape.StrokeDashStyle, shape.StrokeLineCap, shape.StrokeLineJoin, xShape, bottomY, shape.Width, shape.Height);
            } else if (shape.Kind == OfficeShapeKind.Ellipse) {
                DrawEllipse(sb, fillColor, ToHeaderFooterPdfColor(shape.StrokeColor), shape.StrokeWidth, shape.StrokeDashStyle, shape.StrokeLineCap, shape.StrokeLineJoin, xShape, bottomY, shape.Width, shape.Height);
            } else if (shape.Kind == OfficeShapeKind.Polygon) {
                DrawPolygon(sb, fillColor, ToHeaderFooterPdfColor(shape.StrokeColor), shape.StrokeWidth, shape.StrokeDashStyle, shape.StrokeLineCap, shape.StrokeLineJoin, shape.Points, xShape, bottomY, shape.Height, shape.FillRule);
            } else if (shape.Kind == OfficeShapeKind.Path) {
                DrawPath(sb, fillColor, ToHeaderFooterPdfColor(shape.StrokeColor), shape.StrokeWidth, shape.StrokeDashStyle, shape.StrokeLineCap, shape.StrokeLineJoin, shape.PathCommands, xShape, bottomY, shape.Height, shape.FillRule);
            }

            if (shape.ClipPath != null) {
                new ContentStreamBuilder(sb)
                    .RestoreState();
            }
        }

        if (opacityState != null) {
            new ContentStreamBuilder(sb)
                .RestoreState();
        }
        DrawHeaderFooterShapeMarkersAt(sb, page, marked, xShape, bottomY);
    }

}
