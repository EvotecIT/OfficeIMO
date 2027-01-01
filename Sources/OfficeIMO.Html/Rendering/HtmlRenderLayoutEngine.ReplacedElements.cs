using AngleSharp.Dom;
using OfficeIMO.Drawing;
using OfficeIMO.Html.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private double ResolveReplacedImageBoxWidth(IElement element, HtmlRenderBoxStyle style, bool validateSurface = true) {
        if (IsInlineFrameElement(element)) {
            ReplacedContentSize frameSize = ResolveReplacedContentSize(style, 300D, 150D, hasIntrinsicSize: true);
            double frameWidth = frameSize.Width + style.HorizontalInsets;
            if (validateSurface) EnsureReplacedBoxSize(frameWidth, frameSize.Height + style.VerticalInsets);
            return frameWidth;
        }
        byte[]? bytes;
        OfficeImageInfo? imageInfo;
        if (!TryReadInlineSvgSource(element, style.Font.Size, out bytes, out imageInfo)) {
            bytes = null;
            imageInfo = null;
            string sourceDescription = HtmlRenderStyleResolver.DescribeSource(element);
            IReadOnlyList<string> candidates = HtmlImageSourceResolver.SelectImageForRendering(
                element, _baseUri, _resourceUrlPolicy, _options).Sources;
            foreach (string candidate in candidates) {
                if (TryResolveImageSource(candidate, sourceDescription, out bytes, out _, out imageInfo, reportDiagnostics: false)) break;
            }
            if (bytes == null) TryResolveImageSource(
                candidates.FirstOrDefault() ?? element.GetAttribute("src"),
                sourceDescription,
                out bytes,
                out _,
                out imageInfo,
                reportDiagnostics: false);
        }
        bool hasIntrinsicSize = imageInfo != null && imageInfo.Width > 0 && imageInfo.Height > 0;
        bool hasAxisSwappingOrientation = hasIntrinsicSize
            && OfficeImageOrientationNormalizer.TryRead(bytes, out OfficeImageOrientation orientation)
            && orientation is OfficeImageOrientation.Transpose
                or OfficeImageOrientation.Rotate90Clockwise
                or OfficeImageOrientation.Transverse
                or OfficeImageOrientation.Rotate90CounterClockwise;
        // TIFF identification already exposes orientation-normalized dimensions and density,
        // whereas the other metadata readers expose the encoded axes. Swap exactly when the
        // requested CSS orientation differs from the metadata representation.
        bool metadataAppliesOrientation = imageInfo?.Format == OfficeImageFormat.Tiff;
        bool swapsAxes = hasAxisSwappingOrientation
            && style.ApplyEmbeddedImageOrientation != metadataAppliesOrientation;
        double sourceWidth = swapsAxes ? imageInfo!.Height : imageInfo?.Width ?? 0D;
        double sourceHeight = swapsAxes ? imageInfo!.Width : imageInfo?.Height ?? 0D;
        double sourceDpiX = swapsAxes ? imageInfo!.DpiY : imageInfo?.DpiX ?? 96D;
        double sourceDpiY = swapsAxes ? imageInfo!.DpiX : imageInfo?.DpiY ?? 96D;
        double intrinsicWidth = hasIntrinsicSize
            ? sourceWidth * HtmlRenderOptions.CssPixelsPerInch / Math.Max(1D, style.ImageResolutionDpi ?? sourceDpiX)
            : 300D;
        double intrinsicHeight = hasIntrinsicSize
            ? sourceHeight * HtmlRenderOptions.CssPixelsPerInch / Math.Max(1D, style.ImageResolutionDpi ?? sourceDpiY)
            : 150D;
        ApplyBrokenImageIntrinsicSize(element, style, hasIntrinsicSize, bytes, ref intrinsicWidth, ref intrinsicHeight);
        ReplacedContentSize size = ResolveReplacedContentSize(style, intrinsicWidth, intrinsicHeight, hasIntrinsicSize);
        double boxWidth = size.Width + style.HorizontalInsets;
        double boxHeight = size.Height + style.VerticalInsets;
        if (validateSurface) EnsureReplacedBoxSize(boxWidth, boxHeight);
        return boxWidth;
    }

    private double ResolveIntrinsicReplacedImageBoxWidth(IElement element, HtmlRenderBoxStyle style) {
        if (!style.ExplicitWidthUsesPercentage && !style.MaxWidthUsesPercentage)
            return ResolveReplacedImageBoxWidth(element, style);
        // The containing size is indefinite while measuring a parent's intrinsic width.
        // Resolve percentage-sized descendants from their replaced content instead.
        HtmlRenderBoxStyle intrinsicStyle = style.Clone();
        if (intrinsicStyle.ExplicitWidthUsesPercentage) {
            intrinsicStyle.ExplicitWidth = null;
            intrinsicStyle.ExplicitWidthUsesPercentage = false;
        }
        if (intrinsicStyle.MaxWidthUsesPercentage) {
            intrinsicStyle.MaxWidth = null;
            intrinsicStyle.MaxWidthUsesPercentage = false;
        }
        return ResolveReplacedImageBoxWidth(element, intrinsicStyle, validateSurface: false);
    }

    private ReplacedContentSize ResolveReplacedContentSize(
        HtmlRenderBoxStyle style,
        double intrinsicWidth,
        double intrinsicHeight,
        bool hasIntrinsicSize,
        bool useLayoutUnits = true) {
        style = ResolveReplacedIntrinsicLimits(style, intrinsicWidth, intrinsicHeight, hasIntrinsicSize, useLayoutUnits);
        double intrinsicRatio = intrinsicWidth / intrinsicHeight;
        bool useAuthoredRatio = style.AspectRatio.HasValue && (!style.AspectRatioPrefersIntrinsic || !hasIntrinsicSize);
        double preferredRatio = useAuthoredRatio ? style.AspectRatio!.Value : intrinsicRatio;
        double? declaredWidth = ResolveReplacedDimension(style.ExplicitWidth, style.HorizontalInsets, style.BorderBox, useLayoutUnits);
        double? declaredHeight = ResolveReplacedDimension(style.ExplicitHeight, style.VerticalInsets, style.BorderBox, useLayoutUnits);

        double width;
        double height;
        if (declaredWidth.HasValue && declaredHeight.HasValue) {
            width = declaredWidth.Value;
            height = declaredHeight.Value;
        } else if (declaredWidth.HasValue) {
            width = declaredWidth.Value;
            height = width / preferredRatio;
        } else if (declaredHeight.HasValue) {
            height = declaredHeight.Value;
            width = height * preferredRatio;
        } else {
            width = useLayoutUnits ? ResolveUsedReplacedDimension(intrinsicWidth) : intrinsicWidth;
            height = useAuthoredRatio ? width / preferredRatio : intrinsicHeight;
        }

        double minimumWidth = ResolveReplacedDimension(style.MinWidth, style.HorizontalInsets, style.BorderBox, useLayoutUnits) ?? 0.01D;
        double maximumWidth = ResolveReplacedDimension(style.MaxWidth, style.HorizontalInsets, style.BorderBox, useLayoutUnits) ?? double.PositiveInfinity;
        double minimumHeight = ResolveReplacedDimension(style.MinHeight, style.VerticalInsets, style.BorderBox, useLayoutUnits) ?? 0.01D;
        double maximumHeight = ResolveReplacedDimension(style.MaxHeight, style.VerticalInsets, style.BorderBox, useLayoutUnits) ?? double.PositiveInfinity;
        if (declaredWidth.HasValue && declaredHeight.HasValue) {
            width = ClampWithMinimumPrecedence(width, minimumWidth, maximumWidth);
            height = ClampWithMinimumPrecedence(height, minimumHeight, maximumHeight);
        } else if (declaredWidth.HasValue) {
            // A constraint on the auto axis must not resize the definite axis.
            width = ClampWithMinimumPrecedence(width, minimumWidth, maximumWidth);
            height = ClampWithMinimumPrecedence(width / preferredRatio, minimumHeight, maximumHeight);
        } else if (declaredHeight.HasValue) {
            height = ClampWithMinimumPrecedence(height, minimumHeight, maximumHeight);
            width = ClampWithMinimumPrecedence(height * preferredRatio, minimumWidth, maximumWidth);
        } else {
            ConstrainProportionalSize(ref width, ref height, minimumWidth, maximumWidth, minimumHeight, maximumHeight);
        }
        return useLayoutUnits
            ? new ReplacedContentSize(ResolveUsedReplacedDimension(width), ResolveUsedReplacedDimension(height))
            : new ReplacedContentSize(Math.Max(0.01D, width), Math.Max(0.01D, height));
    }

    /// <summary>A content-based limit of an image is the size that the image has without a size in that direction.</summary>
    private HtmlRenderBoxStyle ResolveReplacedIntrinsicLimits(HtmlRenderBoxStyle style, double intrinsicWidth, double intrinsicHeight,
        bool hasIntrinsicSize, bool useLayoutUnits) {
        bool width = style.IntrinsicMinWidth.HasValue || style.IntrinsicMaxWidth.HasValue;
        bool height = style.IntrinsicMinHeight || style.IntrinsicMaxHeight;
        if (!width && !height) return style;
        HtmlRenderBoxStyle resolved = style.Clone();
        resolved.IntrinsicMinWidth = resolved.IntrinsicMaxWidth = null;
        resolved.IntrinsicMinHeight = resolved.IntrinsicMaxHeight = false;
        HtmlRenderBoxStyle unlimited = resolved.Clone();
        if (width) {
            double content = ResolveReplacedContentSize(WithoutWidthConstraints(unlimited), intrinsicWidth, intrinsicHeight, hasIntrinsicSize, useLayoutUnits).Width
                + (style.BorderBox ? style.HorizontalInsets : 0D);
            if (style.IntrinsicMinWidth.HasValue) resolved.MinWidth = content;
            if (style.IntrinsicMaxWidth.HasValue) resolved.MaxWidth = content;
        }
        if (height) {
            unlimited.ExplicitHeight = unlimited.MinHeight = unlimited.MaxHeight = null;
            double content = ResolveReplacedContentSize(unlimited, intrinsicWidth, intrinsicHeight, hasIntrinsicSize, useLayoutUnits).Height
                + (style.BorderBox ? style.VerticalInsets : 0D);
            if (style.IntrinsicMinHeight) resolved.MinHeight = content;
            if (style.IntrinsicMaxHeight) resolved.MaxHeight = content;
        }
        return resolved;
    }

    private ReplacedObjectPlacement ResolveReplacedObjectPlacement(
        HtmlRenderBoxStyle style,
        double contentWidth,
        double contentHeight,
        double intrinsicWidth,
        double intrinsicHeight) {
        double objectWidth = contentWidth;
        double objectHeight = contentHeight;
        if (style.ObjectFit != "fill") {
            double containScale = Math.Min(contentWidth / intrinsicWidth, contentHeight / intrinsicHeight);
            double scale = style.ObjectFit == "cover"
                ? Math.Max(contentWidth / intrinsicWidth, contentHeight / intrinsicHeight)
                : style.ObjectFit == "none" || style.ObjectFit == "scale-down" && containScale >= 1D
                    ? 1D
                    : containScale;
            objectWidth = intrinsicWidth * scale;
            objectHeight = intrinsicHeight * scale;
        }

        if (!HtmlCssReplacedElementParser.TryResolveObjectPosition(
                style.ObjectPosition,
                contentWidth,
                contentHeight,
                objectWidth,
                objectHeight,
                style.Font.Size,
                _styleResolver.RootFontSize,
                CssViewportWidth,
                CssViewportHeight,
                style.ContainerUnitWidth ?? double.NaN,
                style.ContainerUnitHeight ?? double.NaN,
                out double objectX,
                out double objectY, style.CharacterAdvance)) {
            objectX = (contentWidth - objectWidth) / 2D;
            objectY = (contentHeight - objectHeight) / 2D;
        }

        double visibleLeft = Math.Max(0D, objectX);
        double visibleTop = Math.Max(0D, objectY);
        double visibleRight = Math.Min(contentWidth, objectX + objectWidth);
        double visibleBottom = Math.Min(contentHeight, objectY + objectHeight);
        if (visibleRight <= visibleLeft + 0.000001D || visibleBottom <= visibleTop + 0.000001D) return default;

        double cropLeft = Math.Max(0D, (visibleLeft - objectX) / objectWidth);
        double cropTop = Math.Max(0D, (visibleTop - objectY) / objectHeight);
        double cropRight = Math.Max(0D, (objectX + objectWidth - visibleRight) / objectWidth);
        double cropBottom = Math.Max(0D, (objectY + objectHeight - visibleBottom) / objectHeight);
        PreserveVisibleCrop(ref cropLeft, ref cropRight);
        PreserveVisibleCrop(ref cropTop, ref cropBottom);
        OfficeImageSourceCrop crop = cropLeft > 0D || cropTop > 0D || cropRight > 0D || cropBottom > 0D
            ? OfficeImageSourceCrop.FromStrictFractions(cropLeft, cropTop, cropRight, cropBottom)
            : default;
        return new ReplacedObjectPlacement(
            visibleLeft,
            visibleTop,
            visibleRight - visibleLeft,
            visibleBottom - visibleTop,
            crop);
    }

    /// <summary>
    /// Reports embedded content a static render cannot show: media playback, plugin and object payloads,
    /// and frames that load an external document. Fallback children of such elements are still laid out.
    /// Canvas is left to its fallback content because only script draws it, and scripts do not run.
    /// Elements that a browser would not paint (visibility:hidden or collapse) lose nothing and are not reported.
    /// </summary>
    private void ReportUnrenderedEmbeddedContent(IElement element, HtmlRenderBoxStyle style) {
        if (!style.PaintVisible || element.NamespaceUri != HtmlElement.HtmlNamespace) return;
        string tag = element.LocalName.ToLowerInvariant();
        string? detail = tag switch {
            "video" or "audio" => "Media playback is not part of static output; fallback content is laid out instead.",
            "object" or "embed" => "Embedded object payloads are not rendered; fallback content is laid out instead.",
            "iframe" when string.IsNullOrWhiteSpace(element.GetAttribute("srcdoc")) && IsExternalFrameSource(element.GetAttribute("src")) =>
                "Frames that load an external document are not fetched; only srcdoc frames are rendered.",
            _ => null
        };
        if (detail == null) return;
        if (!_reportedEmbeddedContent.Add(element)) return;
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        _diagnostics.Add(
            ComponentName,
            global::OfficeIMO.OfficeDiagnosticCodes.HtmlEmbeddedContentSkipped,
            "Embedded <" + tag + "> content is not drawn.",
            OfficeDiagnosticSeverity.Warning,
            source,
            detail,
            OfficeConversionLossKind.Omission);
    }

    private static bool IsExternalFrameSource(string? source) =>
        !string.IsNullOrWhiteSpace(source) && !string.Equals(source!.Trim(), "about:blank", StringComparison.OrdinalIgnoreCase);

    private void ReportReplacedElementFallbacks(HtmlRenderBoxStyle style, IElement element) {
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        if (style.UnsupportedReplacedElementLayout.Length > 0 && _reportedReplacedElementFallbacks.Add(source)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.ReplacedElementValueUnsupported,
                "A replaced-element sizing or object-placement value used a deterministic fallback.",
                OfficeDiagnosticSeverity.Warning,
                source,
                style.UnsupportedReplacedElementLayout);
        }
    }

    private static double? ResolveReplacedDimension(double? value, double insets, bool borderBox, bool useLayoutUnits) {
        if (!value.HasValue) return null;
        double content = borderBox ? value.Value - insets : value.Value;
        return useLayoutUnits ? ResolveUsedReplacedDimension(content) : Math.Max(0.01D, content);
    }

    // Replaced layout consumes used CSS dimensions before resolving the auto
    // axis. Raw image metadata and the drawing owner's geometry stay unchanged.
    private static double ResolveUsedReplacedDimension(double value) =>
        // Subtracting the remainder avoids overflowing a finite authored length
        // before the existing replaced-surface budget can reject that length.
        Math.Max(0.01D, value - value % (1D / 64D));

    private static double ClampWithMinimumPrecedence(double value, double minimum, double maximum) =>
        Math.Max(minimum, Math.Min(value, maximum));

    private void EnsureReplacedBoxSize(double width, double height) {
        double scale = _options.GetEffectiveScale(width, height);
        double pixelWidth = Math.Ceiling(width * scale);
        double pixelHeight = Math.Ceiling(height * scale);
        bool widthExceeded = double.IsNaN(pixelWidth) || pixelWidth > _options.MaxSurfaceWidth;
        if (widthExceeded || double.IsNaN(pixelHeight) || pixelHeight > _options.MaxSurfaceHeight) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Html,
                widthExceeded ? nameof(_options.MaxSurfaceWidth) : nameof(_options.MaxSurfaceHeight),
                widthExceeded ? _options.MaxSurfaceWidth : _options.MaxSurfaceHeight,
                message: "HTML replaced content exceeded the configured maximum image surface dimensions.");
        }
    }

    private static void PreserveVisibleCrop(ref double start, ref double end) {
        double total = start + end;
        double maximum = 1D - OfficeImageSourceCrop.MinimumVisibleRatio;
        if (total <= maximum) return;
        double scale = maximum / total;
        start *= scale;
        end *= scale;
    }

    private static void ConstrainProportionalSize(
        ref double width,
        ref double height,
        double minimumWidth,
        double maximumWidth,
        double minimumHeight,
        double maximumHeight) {
        width = Math.Max(0.01D, width);
        height = Math.Max(0.01D, height);
        maximumWidth = Math.Max(minimumWidth, maximumWidth);
        maximumHeight = Math.Max(minimumHeight, maximumHeight);
        double minimumScale = Math.Max(minimumWidth / width, minimumHeight / height);
        double maximumScale = Math.Min(maximumWidth / width, maximumHeight / height);
        double scale = Math.Min(Math.Max(1D, minimumScale), maximumScale);
        // Opposing axis constraints can require a non-proportional box. Preserve
        // both bounds rather than overflowing one axis to retain the ratio.
        width = ClampWithMinimumPrecedence(width * scale, minimumWidth, maximumWidth);
        height = ClampWithMinimumPrecedence(height * scale, minimumHeight, maximumHeight);
    }

    private readonly struct ReplacedContentSize {
        internal ReplacedContentSize(double width, double height) {
            Width = width;
            Height = height;
        }

        internal double Width { get; }
        internal double Height { get; }
    }

    private readonly struct ReplacedObjectPlacement {
        internal ReplacedObjectPlacement(double x, double y, double width, double height, OfficeImageSourceCrop sourceCrop) {
            X = x;
            Y = y;
            Width = width;
            Height = height;
            SourceCrop = sourceCrop;
        }

        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal OfficeImageSourceCrop SourceCrop { get; }
        internal bool IsVisible => Width > 0D && Height > 0D;
        internal double FullWidth => !SourceCrop.HasCrop ? Width : Width / Math.Max(
            OfficeImageSourceCrop.MinimumVisibleRatio,
            1D - SourceCrop.Left - SourceCrop.Right);
        internal double FullHeight => !SourceCrop.HasCrop ? Height : Height / Math.Max(
            OfficeImageSourceCrop.MinimumVisibleRatio,
            1D - SourceCrop.Top - SourceCrop.Bottom);
    }
}
