using AngleSharp.Dom;
using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddBoxPaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        IElement source,
        bool paintBorders = true) {
        RecordContainerWidth(source, style, width);
        int boxStart = visuals.Count;
        // A propagated body background leaves no rectangle to measure. Retain
        // the final box here for every layout that paints the body.
        if (_options.Mode == HtmlRenderMode.Continuous && ReferenceEquals(source, _surfaceRootElement)
            && _surfaceRootStyle != null && HasDeclaredCanvasBackground(_surfaceRootStyle)
            && source.ParentElement is { } parent && IsAbsoluteDocumentRoot(parent)) {
            _nestedSurfaceRight = x + width + style.MarginRight;
            _nestedSurfaceBottom = y + height + style.MarginBottom;
        }
        // Record the finalized border box even when it has no background or border paint.
        // Descendant geometry then follows the normal overflow/effect/fragmentation path.
        if ((CapturePrintLayoutBoxes || _options.FlowPlacement != null) && width > 0.0001D && height > 0.0001D) {
            visuals.Add(new HtmlRenderLayoutBox(x, y, width, height, visuals.Count,
                HtmlRenderStyleResolver.DescribeSource(source)));
        }
        if (!style.PaintVisible) {
            MarkClippedBoxPaint(visuals, boxStart, style, source);
            return;
        }
        if (style.Legend != null) {
            y += style.Legend.FrameOffset;
            height = Math.Max(0D, height - style.Legend.FrameOffset);
        }
        int backgroundStart = visuals.Count;
        string sourceDescription = HtmlRenderStyleResolver.DescribeSource(source);
        HtmlResolvedBorderRadii radii = ResolveBoxRadii(style, width, height, source, sourceDescription);
        AddOuterBoxShadows(visuals, style, x, y, width, height, radii, source, sourceDescription);
        AddBoxBackgroundCore(visuals, style, x, y, width, height, style.BorderInsets, radii, sourceDescription, sourceDescription, sourceDescription);
        AddInsetBoxShadows(visuals, style, x, y, width, height, style.BorderInsets, radii, source, sourceDescription);

        if (paintBorders || style.UnsupportedBorderPaint.Length > 0) {
            List<HtmlRenderVisual>? openBorder = style.Legend != null ? new List<HtmlRenderVisual>() : null;
            ICollection<HtmlRenderVisual> border = openBorder ?? visuals;
            if (style.BorderImageLayer != null) AddBorderImagePaint(border, style, x, y, width, height, radii, sourceDescription);
            else AddBorderPaint(border, style, x, y, width, height, radii, source, sourceDescription);
            if (openBorder != null) OpenBorderForLegend(visuals, openBorder, style, x, y, width, height, sourceDescription);
        }
        foreach (HtmlRenderVisual visual in visuals.Skip(backgroundStart)) visual.PaintPhase = HtmlRenderPaintPhase.BlockBackground;
        MarkClippedBoxPaint(visuals, boxStart, style, source);
    }

    private static void MarkClippedBoxPaint(ICollection<HtmlRenderVisual> visuals, int start, HtmlRenderBoxStyle style, IElement source) {
        if (style.OverflowX == "visible" && style.OverflowY == "visible") return;
        foreach (HtmlRenderVisual visual in visuals.Skip(start)) visual.BoxPaintOwner = source;
    }

    internal Dictionary<IElement, double> MeasuredContainerWidths { get; } = new();

    // Style resolution sizes ordinary blocks correctly, so only flex and grid items need measuring.
    // Painting sees their final width, and the last pass over a box is the one that stays.
    private void RecordContainerWidth(IElement source, HtmlRenderBoxStyle style, double borderBoxWidth) {
        if (_computedStyles.Elements.TryGetValue(source, out HtmlComputedStyle? computed) && computed.ContainerInlineSize.HasValue
            && source.ParentElement != null && _computedStyles.Elements.TryGetValue(source.ParentElement, out HtmlComputedStyle? parent)
            && parent.GetValue("display").Trim().ToLowerInvariant() is "flex" or "inline-flex" or "grid" or "inline-grid") {
            MeasuredContainerWidths[source] = Math.Max(0D, borderBoxWidth - style.HorizontalInsets);
        }
    }

    internal bool ContainerEstimatesDiffer(HtmlComputedStyleSet styles) =>
        MeasuredContainerWidths.Any(pair => styles.Elements.TryGetValue(pair.Key, out HtmlComputedStyle? computed)
            && Math.Abs(computed.ContainerInlineSize.GetValueOrDefault() - pair.Value) > 0.5D);

    private void AddBorderImagePaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlResolvedBorderRadii radii,
        string sourceDescription) {
        HtmlRenderBorderInsets insets = style.BorderInsets;
        if (width <= 0D || height <= 0D || insets.Horizontal + insets.Vertical <= 0D) return;
        HtmlRenderBoxStyle imageStyle = style.Clone();
        imageStyle.BackgroundColor = null;
        imageStyle.BackgroundImageLayers = new[] { style.BorderImageLayer! };
        imageStyle.BackgroundImageLayerCount = 1;
        imageStyle.HasDeclaredBackgroundImage = true;
        var paint = new List<HtmlRenderVisual>();
        AddBoxBackgroundCore(paint, imageStyle, x, y, width, height, insets, radii, sourceDescription, sourceDescription, sourceDescription);
        double innerRight = width - style.BorderRightWidth, innerBottom = height - style.BorderBottomWidth;
        OfficeClipPath ring = OfficeClipPath.Path(width, height, new[] {
            OfficePathCommand.MoveTo(0D, 0D), OfficePathCommand.LineTo(width, 0D), OfficePathCommand.LineTo(width, height),
            OfficePathCommand.LineTo(0D, height), OfficePathCommand.Close(),
            OfficePathCommand.MoveTo(style.BorderLeftWidth, style.BorderTopWidth), OfficePathCommand.LineTo(innerRight, style.BorderTopWidth),
            OfficePathCommand.LineTo(innerRight, innerBottom), OfficePathCommand.LineTo(style.BorderLeftWidth, innerBottom), OfficePathCommand.Close()
        }, OfficeFillRule.EvenOdd);
        visuals.Add(new HtmlRenderPathClipGroup(x, y, ring, paint, visuals.Count, source: sourceDescription + ":border-image"));
    }

    private void AddBoxOutlinePaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        IElement source) {
        if (!style.PaintVisible) return;
        string sourceDescription = HtmlRenderStyleResolver.DescribeSource(source);
        HtmlResolvedBorderRadii radii = ResolveBoxRadii(style, width, height, source, sourceDescription);
        int start = visuals.Count;
        AddOutlinePaint(visuals, style, x, y, width, height, radii, source, sourceDescription);
        MarkClippedBoxPaint(visuals, start, style, source);
    }

    private void AddBoxBackground(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBorderInsets borderInsets,
        IElement source,
        string diagnosticSourceDescription,
        string visualSourceDescription,
        OfficeClipPath? borderArea = null) {
        if (!style.PaintVisible) return;
        int backgroundStart = visuals.Count;
        HtmlResolvedBorderRadii radii = ResolveBoxRadii(style, width, height, source, diagnosticSourceDescription);
        AddOuterBoxShadows(visuals, style, x, y, width, height, radii, source, diagnosticSourceDescription);
        AddBoxBackgroundCore(visuals, style, x, y, width, height, borderInsets, radii, HtmlRenderStyleResolver.DescribeSource(source), diagnosticSourceDescription, visualSourceDescription, borderArea);
        AddInsetBoxShadows(visuals, style, x, y, width, height, borderInsets, radii, source, diagnosticSourceDescription);
        foreach (HtmlRenderVisual visual in visuals.Skip(backgroundStart)) visual.PaintPhase = HtmlRenderPaintPhase.BlockBackground;
    }

    private void AddBoxBackgroundCore(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBorderInsets borderInsets,
        HtmlResolvedBorderRadii radii,
        string source,
        string diagnosticSourceDescription,
        string visualSourceDescription,
        OfficeClipPath? borderArea = null) {
        // Outer shadows and outlines can expand a zero-layout box. Its own
        // background still has no paint area, for ordinary and generated boxes.
        if (width <= 0.0001D || height <= 0.0001D) return;
        IReadOnlyList<OfficeBlendMode> blendModes = style.BoxEffects?.BackgroundBlendModes ?? Array.Empty<OfficeBlendMode>();
        ICollection<HtmlRenderVisual>? destination = null;
        if (blendModes.Count > 0 && style.BackgroundImageLayers.Count > 0) {
            destination = visuals;
            visuals = new List<HtmlRenderVisual>();
        }
        List<HtmlRenderVisual>? color = style.BackgroundColorClip == "border-area" && !ReferenceEquals(style, _surfaceRootStyle) ? new() : null;
        AddSolidBoxBackground(color ?? visuals, style, x, y, width, height, borderInsets, radii, visualSourceDescription);
        if (color != null) AddBorderAreaPaint(visuals, color, x, y, width, height, borderInsets, radii, visualSourceDescription, borderArea);

        List<(IReadOnlyList<HtmlRenderVisual> Paint, OfficeBlendMode Mode)>? blended = destination != null ? new() : null;
        AddBackgroundImages(visuals, style, x, y, width, height, borderInsets, radii, source, diagnosticSourceDescription, visualSourceDescription, borderArea, blended);
        if (destination != null) AddBlendedBackground(destination, visuals.ToArray(), blended!, x, y, width, height, visualSourceDescription);
    }

    private void AddBackgroundImages(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBorderInsets borderInsets,
        HtmlResolvedBorderRadii radii,
        string source,
        string diagnosticSourceDescription,
        string visualSourceDescription,
        OfficeClipPath? borderArea = null,
        ICollection<(IReadOnlyList<HtmlRenderVisual> Paint, OfficeBlendMode Mode)>? blended = null) {
        if (style.BackgroundImageLayerCount == 0) return;

        if (style.BackgroundImageLayerCount > _options.MaxBackgroundImageLayers) {
            AddUnsupported(
                HtmlRenderDiagnosticCodes.BackgroundImageLayerLimit,
                "CSS background-image layers beyond the configured per-element limit were omitted.",
                source,
                "layers=" + style.BackgroundImageLayerCount.ToString(CultureInfo.InvariantCulture)
                    + ";limit=" + _options.MaxBackgroundImageLayers.ToString(CultureInfo.InvariantCulture),
                OfficeConversionLossKind.Omission);
        }

        if (style.UnsupportedBackgroundImageLayerCount > 0) {
            AddUnsupported(
                HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported,
                "Unsupported or invalid CSS background image functions were omitted.",
                source,
                "layers=" + style.UnsupportedBackgroundImageLayerCount.ToString(CultureInfo.InvariantCulture),
                OfficeConversionLossKind.Omission);
        }

        if (style.GradientStopLimitExceededCount > 0) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.GradientStopLimitExceeded,
                "CSS gradients exceeded the configured color-stop limit and were omitted.",
                OfficeDiagnosticSeverity.Error,
                diagnosticSourceDescription,
                "gradients=" + style.GradientStopLimitExceededCount.ToString(CultureInfo.InvariantCulture)
                    + ";limit=" + _options.MaxGradientStops.ToString(CultureInfo.InvariantCulture),
                OfficeConversionLossKind.Omission);
        }

        for (int layerIndex = style.BackgroundImageLayers.Count - 1; layerIndex >= 0; layerIndex--) {
            if (blended != null) {
                IReadOnlyList<OfficeBlendMode> modes = style.BoxEffects!.BackgroundBlendModes;
                var layer = new List<HtmlRenderVisual>();
                visuals = layer;
                blended.Add((layer, modes[style.BackgroundImageLayers[layerIndex].AuthoredIndex % modes.Count]));
            }
            List<HtmlRenderVisual>? paint = style.BackgroundImageLayers[layerIndex].Clip == "border-area" && !ReferenceEquals(style, _surfaceRootStyle) ? new() : null;
            AddBackgroundImageLayer(
                paint ?? visuals,
                style,
                style.BackgroundImageLayers[layerIndex],
                layerIndex,
                x,
                y,
                width,
                height,
                borderInsets,
                radii,
                source,
                diagnosticSourceDescription,
                visualSourceDescription);
            if (paint != null) AddBorderAreaPaint(visuals, paint, x, y, width, height, borderInsets, radii, visualSourceDescription, borderArea);
        }
    }

    private static void AddBorderAreaPaint(ICollection<HtmlRenderVisual> visuals, List<HtmlRenderVisual> paint,
        double x, double y, double width, double height, HtmlRenderBorderInsets insets,
        HtmlResolvedBorderRadii radii, string source, OfficeClipPath? borderArea) {
        if (paint.Count == 0 || insets.Horizontal + insets.Vertical <= 0D) return;
        if (borderArea != null) {
            visuals.Add(new HtmlRenderPathClipGroup(x, y, borderArea, paint, visuals.Count, source: source + ":border-area"));
            return;
        }
        // Clip after positioning and tiling so each layer keeps its own origin.
        var commands = new List<OfficePathCommand>();
        AppendRoundedContour(commands, 0D, 0D, width, height, radii);
        double innerWidth = width - insets.Horizontal;
        double innerHeight = height - insets.Vertical;
        if (innerWidth > 0D && innerHeight > 0D) {
            HtmlResolvedBorderRadii inner = radii.Inset(insets.Left, insets.Top, insets.Right, insets.Bottom, innerWidth, innerHeight);
            AppendRoundedContour(commands, insets.Left, insets.Top, innerWidth, innerHeight, inner);
        }
        var ring = OfficeClipPath.Path(width, height, commands, OfficeFillRule.EvenOdd);
        visuals.Add(new HtmlRenderPathClipGroup(x, y, ring, paint, visuals.Count, source: source + ":border-area"));
    }

    private void AddBackgroundImageLayer(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        HtmlRenderBackgroundLayer layer,
        int layerIndex,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBorderInsets borderInsets,
        HtmlResolvedBorderRadii radii,
        string source,
        string diagnosticSourceDescription,
        string visualSourceDescription) {
        string layerSuffix = style.BackgroundImageLayers.Count > 1
            ? "[" + layerIndex.ToString(CultureInfo.InvariantCulture) + "]"
            : string.Empty;
        string layerVisualSource = visualSourceDescription + ":background-image" + layerSuffix;
        BackgroundPaintBox originBox = ResolveBackgroundBox(layer.Origin, x, y, width, height, borderInsets, style, radii);
        BackgroundPaintBox clipBox = ResolveBackgroundBox(layer.Clip, x, y, width, height, borderInsets, style, radii);
        if (clipBox.Width <= 0D || clipBox.Height <= 0D) return;
        double areaX = originBox.X;
        double areaY = originBox.Y;
        double areaWidth = originBox.Width;
        double areaHeight = originBox.Height;
        if (layer.Attachment == "fixed") {
            AddUnsupported(
                HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported,
                "CSS background-attachment:fixed used the element-local static-page positioning area.",
                source,
                "background-attachment=fixed",
                OfficeConversionLossKind.Approximation);
        }
        if (layer.LinearGradient != null || layer.RadialGradient != null || layer.ConicGradient != null) {
            AddGradientBackground(
                visuals,
                style,
                layer,
                areaX,
                areaY,
                areaWidth,
                areaHeight,
                originBox.Radii,
                clipBox,
                source,
                visualSourceDescription + ":background-gradient" + layerSuffix);
            return;
        }

        if (string.IsNullOrWhiteSpace(layer.Source)
            || !TryResolveImageSource(layer.Source!, diagnosticSourceDescription + ":background-image", out byte[]? bytes, out string contentType, out OfficeImageInfo? imageInfo)
            || bytes == null) {
            return;
        }
        var layerVisuals = new List<HtmlRenderVisual>();
        double intrinsicWidth = imageInfo != null && imageInfo.Width > 0
            ? imageInfo.Width * HtmlRenderOptions.CssPixelsPerInch / Math.Max(1D, imageInfo.DpiX)
            : areaWidth;
        double intrinsicHeight = imageInfo != null && imageInfo.Height > 0
            ? imageInfo.Height * HtmlRenderOptions.CssPixelsPerInch / Math.Max(1D, imageInfo.DpiY)
            : areaHeight;
        BackgroundImageSize imageSize = ResolveBackgroundImageSize(layer.Size, areaWidth, areaHeight, intrinsicWidth, intrinsicHeight, style, out bool usedSizeFallback);
        if (usedSizeFallback) {
            AddUnsupported(
                HtmlRenderDiagnosticCodes.BackgroundImageValueUnsupported,
                "A CSS background-size value used a contained deterministic fallback.",
                source,
                layer.Size);
        }

        ResolveBackgroundRepeatModes(layer.Repeat, source, out BackgroundRepeatMode repeatX, out BackgroundRepeatMode repeatY);
        if (imageSize.Width <= 0D || imageSize.Height <= 0D) return;
        imageSize = ApplyRoundBackgroundSize(imageSize, layer.Size, areaWidth, areaHeight, repeatX, repeatY);
        if (imageSize.Width <= 0D || imageSize.Height <= 0D) return;

        // A viewBox fits to the concrete tile, including repeat:round sizing.
        // Without one, retain the intrinsic scene and existing tile projection.
        OfficeDrawing? svgDrawing = null;
        if (string.Equals(contentType, "image/svg+xml", StringComparison.OrdinalIgnoreCase)
            && !TryReadSvgDrawing(
                bytes,
                intrinsicWidth,
                intrinsicHeight,
                diagnosticSourceDescription + ":background-image",
                out svgDrawing,
                viewportWidth: imageInfo?.HasSvgViewBox == true ? imageSize.Width : null,
                viewportHeight: imageInfo?.HasSvgViewBox == true ? imageSize.Height : null)) {
            return;
        }

        OfficeImagePatternLayout pattern = ResolveBackgroundPattern(layer, style, originBox, clipBox, imageSize, repeatX, repeatY);
        double tileX = pattern.Tile.X;
        double tileY = pattern.Tile.Y;
        if (pattern.RepeatX || pattern.RepeatY) {
            long tileCount = pattern.EstimatedTileCount;
            if (TryReserveBackgroundTiles(tileCount, diagnosticSourceDescription)) {
                if (svgDrawing != null) {
                    AddBackgroundDrawingPattern(layerVisuals, svgDrawing, pattern, _options.MaxBackgroundImageTiles, layerVisualSource);
                } else {
                    layerVisuals.Add(new HtmlRenderImagePattern(
                        bytes,
                        contentType,
                        pattern,
                        _options.MaxBackgroundImageTiles,
                        layerVisuals.Count,
                        layerVisualSource));
                }
            } else if (tileCount > 0L) {
                if (svgDrawing != null) AddVisibleBackgroundDrawing(layerVisuals, svgDrawing, tileX, tileY, imageSize.Width, imageSize.Height, clipBox.X, clipBox.Y, clipBox.Width, clipBox.Height, layerVisualSource);
                else AddVisibleBackgroundImage(layerVisuals, bytes, contentType, tileX, tileY, imageSize.Width, imageSize.Height, clipBox.X, clipBox.Y, clipBox.Width, clipBox.Height, layerVisualSource);
            }
        } else {
            if (svgDrawing != null) AddVisibleBackgroundDrawing(layerVisuals, svgDrawing, tileX, tileY, imageSize.Width, imageSize.Height, clipBox.X, clipBox.Y, clipBox.Width, clipBox.Height, layerVisualSource);
            else AddVisibleBackgroundImage(layerVisuals, bytes, contentType, tileX, tileY, imageSize.Width, imageSize.Height, clipBox.X, clipBox.Y, clipBox.Width, clipBox.Height, layerVisualSource);
        }
        AddBoxClipVisuals(
            visuals,
            layerVisuals,
            clipBox.X,
            clipBox.Y,
            clipBox.Width,
            clipBox.Height,
            clipBox.Radii,
            layerVisualSource + ":clip");

    }

    private static BackgroundPaintBox ResolveBackgroundBox(
        string box,
        double x,
        double y,
        double width,
        double height,
        HtmlRenderBorderInsets borderInsets,
        HtmlRenderBoxStyle style,
        HtmlResolvedBorderRadii radii) {
        double top = 0D;
        double right = 0D;
        double bottom = 0D;
        double left = 0D;
        if (box == "padding-box" || box == "content-box") {
            top += borderInsets.Top;
            right += borderInsets.Right;
            bottom += borderInsets.Bottom;
            left += borderInsets.Left;
        }
        if (box == "content-box") {
            top += AuthoredPaddingTop(style);
            right += style.PaddingRight;
            bottom += style.PaddingBottom;
            left += style.PaddingLeft;
        }

        double boxWidth = Math.Max(0D, width - left - right);
        double boxHeight = Math.Max(0D, height - top - bottom);
        return new BackgroundPaintBox(
            x + left,
            y + top,
            boxWidth,
            boxHeight,
            radii.Inset(left, top, right, bottom, boxWidth, boxHeight));
    }

    private HtmlResolvedBorderRadii ResolveBoxRadii(HtmlRenderBoxStyle style, double width, double height,
        IElement source, string sourceDescription) => ResolveBoxRadii(style, width, height, source, null, sourceDescription);

    private HtmlResolvedBorderRadii ResolveBoxRadii(HtmlRenderBoxStyle style, double width, double height,
        IElement? source, string? diagnosticSource, string sourceDescription) {
        if (HtmlCssBorderRadiusParser.TryResolve(
            style,
            width,
            height,
            _styleResolver.RootFontSize,
            CssViewportWidth,
            CssViewportHeight,
            style.ContainerUnitWidth ?? double.NaN,
            style.ContainerUnitHeight ?? double.NaN,
            out HtmlResolvedBorderRadii radii,
            out string detail)) {
            return radii.WithCornerShapes(style.CornerCurvatures);
        }
        if (_reportedBorderRadiusFallbacks.Add(sourceDescription)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.BorderRadiusValueUnsupported,
                "A CSS border radius used square-corner fallback.",
                OfficeDiagnosticSeverity.Warning,
                source != null ? HtmlRenderStyleResolver.DescribeSource(source) : diagnosticSource,
                detail);
        }
        return default;
    }

    private static OfficeShape CreateBoxShape(double width, double height, HtmlResolvedBorderRadii radii) {
        HtmlResolvedBorderRadii normalized = radii.Normalize(width, height);
        if (normalized.IsZero) return OfficeShape.Rectangle(width, height);
        return normalized.IsUniformCircular
            ? OfficeShape.RoundedRectangle(width, height, normalized.BoundedUniformRadius(width, height))
            : OfficeShape.Path(normalized.CreatePathCommands(width, height));
    }

    private static void AddVisibleBackgroundImage(
        ICollection<HtmlRenderVisual> visuals,
        byte[] bytes,
        string contentType,
        double tileX,
        double tileY,
        double tileWidth,
        double tileHeight,
        double areaX,
        double areaY,
        double areaWidth,
        double areaHeight,
        string visualSourceDescription) {
        double visibleLeft = Math.Max(tileX, areaX);
        double visibleTop = Math.Max(tileY, areaY);
        double visibleRight = Math.Min(tileX + tileWidth, areaX + areaWidth);
        double visibleBottom = Math.Min(tileY + tileHeight, areaY + areaHeight);
        if (visibleRight <= visibleLeft || visibleBottom <= visibleTop) return;

        OfficeImageSourceCrop crop = OfficeImageSourceCrop.FromStrictFractions(
            Math.Max(0D, (visibleLeft - tileX) / tileWidth),
            Math.Max(0D, (visibleTop - tileY) / tileHeight),
            Math.Max(0D, (tileX + tileWidth - visibleRight) / tileWidth),
            Math.Max(0D, (tileY + tileHeight - visibleBottom) / tileHeight));
        visuals.Add(new HtmlRenderImage(
            bytes,
            contentType,
            visibleLeft,
            visibleTop,
            visibleRight - visibleLeft,
            visibleBottom - visibleTop,
            visuals.Count,
            source: visualSourceDescription,
            sourceCrop: crop));
    }

}
