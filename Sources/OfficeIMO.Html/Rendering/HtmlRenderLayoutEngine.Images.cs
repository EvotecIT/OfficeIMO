using AngleSharp.Dom;
using OfficeIMO.Drawing;
using OfficeIMO.Html.Dom;
using System.Text;
using System.Xml.Linq;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly Dictionary<IElement, string> _imageAnchorNames = new();
    // Sizing and painting one inline SVG ask for its source several times. The source follows from the element, this
    // layout's computed styles, its font size and the context its relative font sizes resolve in.
    private readonly Dictionary<IElement, InlineSvgSource> _inlineSvgSources = new();

    private readonly struct InlineSvgSource {
        internal InlineSvgSource(double fontSize, HtmlRenderStyleResolver.LengthContext context, byte[] bytes, OfficeImageInfo? info) {
            FontSize = fontSize;
            Context = context;
            Bytes = bytes;
            Info = info;
        }

        internal double FontSize { get; }
        internal HtmlRenderStyleResolver.LengthContext Context { get; }
        internal byte[] Bytes { get; }
        internal OfficeImageInfo? Info { get; }
    }

    private HtmlRenderFlowBlock LayoutImage(IElement element, double containingWidth, HtmlRenderBoxStyle style, string? inheritedLink = null) {
        if (IsInlineFrameElement(element)) return LayoutFrame(element, containingWidth, style);
        string? editableImageKey = HtmlEditableLayoutProjector.GetImageSourceKey(element);
        string sourceDescription = string.IsNullOrWhiteSpace(editableImageKey)
            ? HtmlRenderStyleResolver.DescribeSource(element)
            : HtmlEditableLayoutProjector.DescribeImageSource(editableImageKey);
        IReadOnlyList<string> candidates = IsInlineSvgElement(element)
            ? Array.Empty<string>()
            : HtmlImageSourceResolver.SelectImageForRendering(element, _baseUri, _resourceUrlPolicy, _options).Sources;
        string? source = candidates.FirstOrDefault() ?? element.GetAttribute("src");
        byte[]? bytes = null;
        string contentType = string.Empty;
        OfficeImageInfo? imageInfo = null;
        bool normalizationRejected = false;
        if (TryReadInlineSvgSource(element, style.Font.Size, out byte[]? inlineSvg, out OfficeImageInfo? inlineSvgInfo)) {
            bytes = inlineSvg;
            contentType = "image/svg+xml";
            imageInfo = inlineSvgInfo;
        } else {
            foreach (string candidate in candidates) {
                if (TryResolveImageSource(candidate, sourceDescription, out bytes, out contentType, out imageInfo, reportDiagnostics: false)) {
                    source = candidate;
                    break;
                }
            }
            if (bytes == null) TryResolveImageSource(source, sourceDescription, out bytes, out contentType, out imageInfo);
        }
        NormalizeImageOrientation(element, style.ApplyEmbeddedImageOrientation, sourceDescription,
            ref bytes, ref contentType, ref imageInfo, out normalizationRejected);
        bool hasIntrinsicSize = imageInfo != null && imageInfo.Width > 0 && imageInfo.Height > 0;
        double intrinsicWidth = hasIntrinsicSize
            ? imageInfo!.Width * HtmlRenderOptions.CssPixelsPerInch / Math.Max(1D, style.ImageResolutionDpi ?? imageInfo.DpiX)
            : 300D;
        double intrinsicHeight = hasIntrinsicSize
            ? imageInfo!.Height * HtmlRenderOptions.CssPixelsPerInch / Math.Max(1D, style.ImageResolutionDpi ?? imageInfo.DpiY)
            : 150D;
        ApplyBrokenImageIntrinsicSize(element, style, hasIntrinsicSize, bytes, ref intrinsicWidth, ref intrinsicHeight);
        ReplacedContentSize contentSize = ResolveReplacedContentSize(style, intrinsicWidth, intrinsicHeight, hasIntrinsicSize);
        double boxWidth = contentSize.Width + style.HorizontalInsets;
        double boxHeight = contentSize.Height + style.VerticalInsets;
        EnsureReplacedBoxSize(boxWidth, boxHeight);
        var visuals = new List<HtmlRenderVisual>();
        var objectVisuals = new List<HtmlRenderVisual>();
        AddBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        double imageX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        double imageY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        string? link = inheritedLink ?? ResolveAncestorLink(element);
        bool decorative = HtmlAccessibilitySemantics.IsDecorativeImage(element);
        string? alternativeText = decorative ? null : HtmlAccessibilitySemantics.GetImageAccessibleName(element);
        ReplacedObjectPlacement placement = ResolveReplacedObjectPlacement(
            style,
            contentSize.Width,
            contentSize.Height,
            intrinsicWidth,
            intrinsicHeight);
        bool addedObject = false;
        if (bytes != null && bytes.Length > 0 && placement.IsVisible) {
            if (string.Equals(contentType, "image/svg+xml", StringComparison.OrdinalIgnoreCase)) {
                // External SVG without a viewBox keeps its intrinsic user space
                // and the existing image projection; inline SVG owns a viewport.
                bool useSvgViewport = IsInlineSvgElement(element) || imageInfo?.HasSvgViewBox == true;
                if (TryReadSvgDrawing(
                    bytes,
                    hasIntrinsicSize ? intrinsicWidth : 0D,
                    hasIntrinsicSize ? intrinsicHeight : 0D,
                    sourceDescription,
                    out OfficeDrawing? svgDrawing,
                    viewportWidth: useSvgViewport ? placement.FullWidth : null,
                    viewportHeight: useSvgViewport ? placement.FullHeight : null,
                    requireAuthoredRasterSafety: IsInlineSvgElement(element)) && svgDrawing != null) {
                    AddSvgImageVisual(objectVisuals, svgDrawing, bytes, imageX, imageY, placement, alternativeText,
                        link, sourceDescription, GetSemanticSourceOrder(element), blendsWithBackdrop: IsInlineSvgElement(element));
                    addedObject = true;
                }
            } else {
                objectVisuals.Add(new HtmlRenderImage(
                    bytes,
                    contentType,
                    imageX + placement.X,
                    imageY + placement.Y,
                    placement.Width,
                    placement.Height,
                    objectVisuals.Count,
                    alternativeText,
                    link,
                    sourceDescription,
                    placement.SourceCrop) { SemanticSourceOrder = GetSemanticSourceOrder(element) });
                addedObject = true;
            }
        }
        if (!addedObject && placement.IsVisible && !normalizationRejected) {
            OfficeShape placeholder = OfficeShape.Rectangle(placement.Width, placement.Height);
            // Keep the missing image's hit area without painting over its authored CSS background.
            placeholder.FillColor = OfficeColor.Transparent;
            placeholder.StrokeWidth = 0D;
            objectVisuals.Add(new HtmlRenderShape(placeholder, imageX + placement.X, imageY + placement.Y, objectVisuals.Count,
                link, sourceDescription, isAtomicReplacedPlaceholder: true));
            if (style.Font.Size > 0D && !string.IsNullOrWhiteSpace(alternativeText)) {
                AddMissingImageAlternativeText(objectVisuals, alternativeText!, imageX + placement.X,
                    imageY + placement.Y, placement.Width, placement.Height, style, link, sourceDescription,
                    GetSemanticSourceOrder(element));
            }
        }
        HtmlResolvedBorderRadii outerRadii = ResolveBoxRadii(style, boxWidth, boxHeight, element, sourceDescription);
        HtmlResolvedBorderRadii contentRadii = outerRadii.Inset(
            style.BorderLeftWidth + style.PaddingLeft,
            style.BorderTopWidth + style.PaddingTop,
            style.BorderRightWidth + style.PaddingRight,
            style.BorderBottomWidth + style.PaddingBottom,
            contentSize.Width,
            contentSize.Height);
        AddBoxClipVisuals(
            visuals,
            objectVisuals,
            imageX,
            imageY,
            contentSize.Width,
            contentSize.Height,
            contentRadii,
            sourceDescription + ":content-clip");
        ReportReplacedElementFallbacks(style, element);
        AddBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        if (!style.PaintVisible) visuals.Clear();

        double outerHeight = style.MarginTop + boxHeight + style.MarginBottom;
        var block = new HtmlRenderFlowBlock(containingWidth, outerHeight, visuals, style.BreakBefore, style.BreakAfter, style.AvoidBreakInside, sourceDescription, pageName: style.PageName);
        if (!decorative || style.SemanticArtifact) return block;
        block = WrapSemanticBlock(block, HtmlRenderSemanticGroupRole.Artifact, sourceDescription,
            "html-decorative-image:" + GetSemanticNodeId(element).ToString(System.Globalization.CultureInfo.InvariantCulture));
        // Artifact paint must not suppress an enclosing anchor's interaction.
        if (link != null && style.PaintVisible && placement.IsVisible) {
            var interactions = new List<HtmlRenderVisual>(block.Visuals);
            var linkArea = OfficeShape.Rectangle(placement.Width, placement.Height);
            linkArea.FillColor = OfficeColor.Transparent;
            linkArea.StrokeWidth = 0D;
            var hitArea = new HtmlRenderShape(linkArea, imageX + placement.X, imageY + placement.Y,
                0, link, ResolveImageLinkDescription(element, sourceDescription));
            AddBoxClipVisuals(interactions, new[] { hitArea }, imageX, imageY, contentSize.Width,
                contentSize.Height, contentRadii, sourceDescription + ":link-clip");
            block = block.WithVisuals(interactions);
        }
        return block;
    }

    /// <summary>Names a decorative image's separate link interaction from its enclosing anchor.</summary>
    private string ResolveImageLinkDescription(IElement element, string fallback) {
        for (IElement? current = element; current != null; current = current.ParentElement) {
            if (!current.LocalName.Equals("a", StringComparison.OrdinalIgnoreCase)) continue;
            if (!_imageAnchorNames.TryGetValue(current, out string? name)) {
                name = HtmlAccessibilitySemantics.GetAccessibleName(current, includeTextFallback: true);
                _imageAnchorNames.Add(current, name);
            }
            return string.IsNullOrWhiteSpace(name) ? fallback : name;
        }
        return fallback;
    }

    private double ResolveFloatingImageOuterWidth(IElement element, HtmlRenderBoxStyle style) {
        return Math.Max(1D, style.MarginLeft + ResolveReplacedImageBoxWidth(element, style) + style.MarginRight);
    }

    private static bool IsReplacedImageElement(IElement element) =>
        IsReplacedImageElementTag(element.LocalName);

    private static bool IsReplacedImageElementTag(string tagName) =>
        tagName.Equals("img", StringComparison.OrdinalIgnoreCase)
        || tagName.Equals("svg", StringComparison.OrdinalIgnoreCase)
        || tagName.Equals("iframe", StringComparison.OrdinalIgnoreCase);

    private static bool IsInlineFrameElement(IElement element) =>
        element.LocalName.Equals("iframe", StringComparison.OrdinalIgnoreCase)
        && element.NamespaceUri == HtmlElement.HtmlNamespace;

    private static bool IsInlineSvgElement(IElement element) =>
        element.LocalName.Equals("svg", StringComparison.OrdinalIgnoreCase);

    private bool TryReadInlineSvgSource(
        IElement element,
        double resolvedRootFontSize,
        out byte[]? bytes,
        out OfficeImageInfo? imageInfo) {
        bytes = null;
        imageInfo = null;
        if (!IsInlineSvgElement(element)) return false;
        HtmlRenderStyleResolver.LengthContext context = _styleResolver.CurrentLengthContext;
        if (_inlineSvgSources.TryGetValue(element, out InlineSvgSource known)
            && known.FontSize.Equals(resolvedRootFontSize) && known.Context.Equals(context)) {
            bytes = known.Bytes;
            imageInfo = known.Info;
            return true;
        }

        bool resolvesLinks = false;
        string source = element.OuterHtml;
        try {
            XElement svg = ParseInlineSvg(source);
            IReadOnlyList<IElement> htmlElements = new[] { element }
                .Concat(element.QuerySelectorAll("*").OfType<IElement>())
                .ToArray();
            IReadOnlyList<XElement> svgElements = svg.DescendantsAndSelf().ToArray();
            int count = Math.Min(htmlElements.Count, svgElements.Count);
            var fontSizes = new Dictionary<IElement, double>();
            for (int index = 0; index < count; index++) {
                IElement current = htmlElements[index];
                resolvesLinks |= ResolveInlineSvgLinks(current, svgElements[index]);
                double inheritedFontSize = current.ParentElement != null && fontSizes.TryGetValue(current.ParentElement, out double parentSize)
                    ? parentSize : resolvedRootFontSize;
                if (!_computedStyles.Elements.TryGetValue(current, out HtmlComputedStyle? computed)) {
                    fontSizes[current] = inheritedFontSize;
                    continue;
                }
                string fontSizeValue = computed.GetValue("font-size");
                bool hasSpecifiedFontSize = HasSpecifiedSvgFontSize(computed);
                string? presentationFontSize = hasSpecifiedFontSize ? null : current.GetAttribute("font-size");
                // CSS font sizes use the HTML used-value context. Presentation attributes remain
                // in SVG for its tolerant reader; their value also establishes descendant em/% context.
                double usedFontSize = index == 0 && string.IsNullOrWhiteSpace(presentationFontSize)
                    ? resolvedRootFontSize
                    : computed.IsResetValue("font-size")
                    ? _options.DefaultFontSize
                    : hasSpecifiedFontSize && computed.IsInheritedValue("font-size")
                    ? inheritedFontSize
                    : !hasSpecifiedFontSize && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(presentationFontSize, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double presentationSize)
                        && !double.IsNaN(presentationSize) && !double.IsInfinity(presentationSize) && presentationSize >= 0D
                    ? presentationSize
                    : _styleResolver.ResolveFontSize(hasSpecifiedFontSize ? fontSizeValue : presentationFontSize ?? string.Empty,
                        inheritedFontSize, _styleResolver.RootFontSize);
                fontSizes[current] = usedFontSize;
                bool projectFontSize = hasSpecifiedFontSize || index == 0 && string.IsNullOrWhiteSpace(presentationFontSize);
                string computedSvgStyle = BuildInlineSvgComputedStyle(computed, projectFontSize ? usedFontSize : null);
                if (computedSvgStyle.Length > 0) svgElements[index].SetAttributeValue("style", computedSvgStyle);
            }
            resolvesLinks |= AppendReferencedDocumentSvg(element, svg);
            source = svg.ToString(SaveOptions.DisableFormatting);
        } catch (System.Xml.XmlException) {
            // The bounded SVG reader reports malformed XML through its normal parse result.
        }
        bytes = Encoding.UTF8.GetBytes(source);
        if (OfficeImageReader.TryIdentify(bytes, ".svg", out OfficeImageInfo identified)) {
            imageInfo = identified;
        }
        // Resolving a link can report a diagnostic, so a source with links is read again each time.
        if (!resolvesLinks) _inlineSvgSources[element] = new InlineSvgSource(resolvedRootFontSize, context, bytes, imageInfo);
        return true;
    }

    /// <summary>Applies the link rules of the document to a link in an inline drawing. Links inside the drawing are left to its reader.</summary>
    private bool ResolveInlineSvgLinks(IElement source, XElement element) {
        if (!source.LocalName.Equals("a", StringComparison.OrdinalIgnoreCase)) return false;
        bool resolved = false;
        foreach (XAttribute href in element.Attributes().Where(attribute => attribute.Name.LocalName == "href").ToArray()) {
            if (href.Value.TrimStart().StartsWith("#", StringComparison.Ordinal)) continue;
            resolved = true;
            string? link = ResolveSafeLink(href.Value, source);
            if (link == null) href.Remove();
            else href.Value = link;
        }
        return resolved;
    }

    private static bool HasSpecifiedSvgFontSize(HtmlComputedStyle computed) => computed.IsSpecifiedValue("font-size")
        || computed.IsResetValue("font-size")
        || !computed.IsImplicitlyInheritedValue("font-size")
            && (computed.IsInheritedValue("font-size") || !string.IsNullOrWhiteSpace(computed.GetValue("font-size")));

    private static string BuildInlineSvgComputedStyle(HtmlComputedStyle computed, double? fontSize, bool includeInherited = true) {
        var style = new StringBuilder();
        foreach (KeyValuePair<string, string> property in computed.Properties) {
            if (property.Key.Equals("font-size", StringComparison.OrdinalIgnoreCase)) continue;
            if (!includeInherited && computed.IsInheritedValue(property.Key)) continue;
            if (!property.Key.StartsWith("--", StringComparison.Ordinal)
                && !IsSvgComputedStyleProperty(property.Key)) continue;
            if (style.Length > 0) style.Append(';');
            style.Append(property.Key).Append(':').Append(property.Value);
        }
        if (fontSize.HasValue) {
            if (style.Length > 0) style.Append(';');
            style.Append("font-size:").Append(OfficeIMO.Core.Internal.OfficeRoundTripText.Format(fontSize.Value, System.Globalization.CultureInfo.InvariantCulture)).Append("px");
        }
        return style.ToString();
    }

    private static bool IsSvgComputedStyleProperty(string name) => name.ToLowerInvariant() is
        "color" or "fill" or "fill-opacity" or "fill-rule" or "stroke" or "stroke-width"
        or "stroke-opacity" or "stroke-dasharray" or "stroke-dashoffset" or "stroke-linecap"
        or "stroke-linejoin" or "stroke-miterlimit" or "opacity" or "display" or "visibility"
        or "font-family" or "font-size" or "font-style" or "font-weight" or "font-stretch" or "line-height"
        or "writing-mode" or "text-orientation" or "text-anchor" or "dominant-baseline"
        or "alignment-baseline" or "baseline-shift" or "transform" or "clip-path" or "filter" or "mask"
        or "mix-blend-mode" or "marker-start" or "marker-mid" or "marker-end";

    private bool TryReadSvgDrawing(
        byte[] bytes,
        double fallbackWidth,
        double fallbackHeight,
        string sourceDescription,
        out OfficeDrawing? drawing,
        double? viewportWidth = null,
        double? viewportHeight = null,
        bool requireAuthoredRasterSafety = false) {
        var readerOptions = new OfficeSvgDrawingReaderOptions {
            CancellationToken = _cancellationToken,
            ViewportWidth = viewportWidth,
            ViewportHeight = viewportHeight,
            DefaultFontFamily = _options.DefaultFontFamily,
            RootFontSize = requireAuthoredRasterSafety ? _styleResolver.CurrentLengthContext.RootFontSize : null,
            OperationSourceCache = requireAuthoredRasterSafety ? null : _options.SvgSourceCache,
            FontTextUsageObserver = _fontUsage == null ? null : _fontUsage.Observe
        };
        // A concrete viewport also belongs to external SVG images. Keep the
        // authored inline-SVG safety boundary independent of viewport sizing.
        bool canRasterizeSvg = _options.ImageCodec != null
            && (!requireAuthoredRasterSafety || OfficeSvgDrawingReader.IsWithinSafetyLimits(bytes, readerOptions));
        readerOptions.Fonts.AddRange(_fonts);
        // The renderer declines content nested deeper than the limit, which is then reported.
        readerOptions.ForeignObjectRenderer = RenderSvgForeignObject;
        if (OfficeSvgDrawingReader.TryRead(bytes, readerOptions, out drawing, out int unsupportedFeatures) && drawing != null) {
            if (unsupportedFeatures > 0) {
                if (canRasterizeSvg &&
                    TryRasterizeSvgFallback(bytes, drawing.Width, drawing.Height, sourceDescription, unsupportedFeatures, out OfficeDrawing? rasterFallback)) {
                    drawing = rasterFallback;
                    return true;
                }
                _diagnostics.Add(
                    ComponentName,
                    HtmlRenderDiagnosticCodes.SvgContentUnsupported,
                    "Unsupported SVG content was omitted while supported vector content remained active.",
                    OfficeDiagnosticSeverity.Warning,
                    sourceDescription,
                    "features=" + unsupportedFeatures,
                    OfficeConversionLossKind.Omission);
            }
            return true;
        }

        if (canRasterizeSvg &&
            TryRasterizeSvgFallback(bytes, fallbackWidth, fallbackHeight, sourceDescription, null, out drawing)) {
            return true;
        }

        _diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.SvgContentUnsupported,
            "The SVG image could not be interpreted as a bounded shared vector scene.",
            OfficeDiagnosticSeverity.Warning,
            sourceDescription,
            "image/svg+xml",
            OfficeConversionLossKind.Omission);
        return false;
    }

    private OfficeDrawing? RenderSvgForeignObject(OfficeSvgForeignObjectContext context) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (_options.SvgForeignObjectDepth >= _options.MaxSvgForeignObjectDepth) return null;

        string width = context.Width.ToString("0.################", System.Globalization.CultureInfo.InvariantCulture);
        string height = context.Height.ToString("0.################", System.Globalization.CultureInfo.InvariantCulture);
        string source = "<!doctype html><html><head><meta charset='utf-8'><style>"
            + "html,body{margin:0;padding:0;width:" + width + "px;height:" + height + "px;overflow:hidden;background:transparent}"
            + "</style></head><body>" + context.Html + "</body></html>";
        HtmlConversionLimits limits = HtmlConversionLimits.UntrustedDefaults;
        limits.MaxHtmlNodes = Math.Min(limits.MaxHtmlNodes ?? int.MaxValue, _options.MaxSvgForeignObjectHtmlNodes);
        limits.MaxHtmlDepth = Math.Min(limits.MaxHtmlDepth ?? int.MaxValue, _options.MaxLayoutDepth);
        var conversionOptions = new HtmlLoadOptions {
            BaseUri = _baseUri,
            UrlPolicy = _options.UrlPolicy.Clone(),
            ResourceUrlPolicy = _options.GetResourceUrlPolicy().Clone(),
            Limits = limits,
            IncludeNormalizedHtml = false,
            BodyContentsOnly = true
        };
        HtmlConversionDocument nestedDocument = HtmlConversionDocument.Parse(source, conversionOptions);
        HtmlRenderOptions nestedOptions = _options.Clone();
        nestedOptions.Mode = HtmlRenderMode.Continuous;
        nestedOptions.ViewportWidth = context.Width;
        nestedOptions.CssMediaWidthOverride = null;
        nestedOptions.CssMediaHeightOverride = null;
        nestedOptions.ViewportHeight = context.Height;
        nestedOptions.Margins = HtmlRenderMargins.All(0D);
        nestedOptions.HonorCssPageRules = false;
        nestedOptions.AutoFitWidePrintRoot = false;
        nestedOptions.FlowPlacement = null;
        nestedOptions.PrintFitContentWidth = null;
        nestedOptions.PrintFitScale = null;
        nestedOptions.BackgroundColor = OfficeColor.Transparent;
        nestedOptions.LossPolicy = OfficeLossPolicy.Report;
        nestedOptions.MaxHtmlNodes = Math.Min(nestedOptions.MaxHtmlNodes, _options.MaxSvgForeignObjectHtmlNodes);
        nestedOptions.SvgForeignObjectDepth = _options.SvgForeignObjectDepth + 1;
        nestedOptions.ResourceResolver = null;
        nestedOptions.SynchronousResourceResolver = null;
        nestedOptions.AdditionalStylesheets.Clear();

        HtmlRenderDocument rendered = HtmlRenderEngine.RenderEmbedded(nestedDocument, nestedOptions, _resources, _cancellationToken);
        _diagnostics.AddRange(rendered.NativeDiagnostics);
        HtmlRenderPage page = rendered.Pages[0];
        OfficeDrawing nested = page.CreateDrawing(_cancellationToken);
        if (Math.Abs(nested.Width - context.Width) <= 0.0001D
            && Math.Abs(nested.Height - context.Height) <= 0.0001D) return nested;

        var clipped = new OfficeDrawing(context.Width, context.Height);
        clipped.AddClippedDrawing(
            nested,
            0D,
            0D,
            OfficeClipPath.Rectangle(context.Width, context.Height));
        return clipped;
    }

    private bool TryRasterizeSvgFallback(
        byte[] bytes,
        double width,
        double height,
        string sourceDescription,
        int? unsupportedFeatures,
        out OfficeDrawing? drawing) {
        drawing = null;
        if (_options.ImageCodec == null) return false;
        try {
            _cancellationToken.ThrowIfCancellationRequested();
            if (!_options.ImageCodec.TryDecode(bytes, "image/svg+xml", out OfficeRasterImage? raster) || raster == null) return false;
            _cancellationToken.ThrowIfCancellationRequested();
            long pixels = checked((long)raster.Width * raster.Height);
            if (pixels > _options.MaxRasterPixels
                || raster.Width > _options.MaxSurfaceWidth
                || raster.Height > _options.MaxSurfaceHeight) return false;
            byte[] png = OfficeRasterImageEncoder.Encode(
                raster,
                OfficeImageExportFormat.Png,
                _options.RasterEncoding,
                _options.MaxResourceBytes,
                _cancellationToken);
            _cancellationToken.ThrowIfCancellationRequested();
            double resolvedWidth = width > 0D ? width : raster.Width;
            double resolvedHeight = height > 0D ? height : raster.Height;
            var fallback = new OfficeDrawing(resolvedWidth, resolvedHeight);
            fallback.AddImage(
                png,
                "image/png",
                new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, resolvedWidth, resolvedHeight)));
            drawing = fallback;
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.SvgRasterFallback,
                "A caller-supplied codec rasterized unsupported SVG features.",
                OfficeDiagnosticSeverity.Information,
                sourceDescription,
                "features=" + (unsupportedFeatures.HasValue
                    ? unsupportedFeatures.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    : "managed-parse-failed") + ";pixels=" + pixels,
                OfficeConversionLossKind.Approximation);
            return true;
        } catch (Exception exception) when (exception is not OperationCanceledException &&
                                            exception is not OutOfMemoryException &&
                                            exception is not StackOverflowException) {
            return false;
        }
    }

    private static void AddSvgImageVisual(
        ICollection<HtmlRenderVisual> visuals,
        OfficeDrawing drawing,
        byte[] imageBytes,
        double imageX,
        double imageY,
        ReplacedObjectPlacement placement,
        string? alternativeText,
        string? link,
        string sourceDescription,
        int? semanticSourceOrder,
        bool blendsWithBackdrop) {
        double visibleX = imageX + placement.X;
        double visibleY = imageY + placement.Y;
        if (!placement.SourceCrop.HasCrop) {
            visuals.Add(new HtmlRenderDrawing(
                drawing,
                visibleX,
                visibleY,
                placement.Width,
                placement.Height,
                visuals.Count,
                alternativeText,
                link,
                sourceDescription,
                imageBytes: imageBytes,
                imageContentType: "image/svg+xml",
                sourceCrop: placement.SourceCrop) { SemanticSourceOrder = semanticSourceOrder, BlendsWithBackdrop = blendsWithBackdrop });
            return;
        }

        double fullWidth = placement.FullWidth;
        double fullHeight = placement.FullHeight;
        var child = new HtmlRenderDrawing(
            drawing,
            visibleX - fullWidth * placement.SourceCrop.Left,
            visibleY - fullHeight * placement.SourceCrop.Top,
            fullWidth,
            fullHeight,
            0,
            alternativeText,
            link,
            sourceDescription,
            imageBytes: imageBytes,
            imageContentType: "image/svg+xml",
            sourceCrop: placement.SourceCrop,
            imageX: visibleX,
            imageY: visibleY,
            imageWidth: placement.Width,
            imageHeight: placement.Height) { SemanticSourceOrder = semanticSourceOrder, BlendsWithBackdrop = blendsWithBackdrop };
        visuals.Add(new HtmlRenderClipGroup(
            visibleX,
            visibleY,
            placement.Width,
            placement.Height,
            clipHorizontal: true,
            clipVertical: true,
            new[] { child },
            visuals.Count,
            sourceDescription + ":object-fit-clip"));
    }

    private bool TryResolveImageSource(
        string? source,
        string sourceDescription,
        out byte[]? bytes,
        out string contentType,
        out OfficeImageInfo? imageInfo,
        bool reportDiagnostics = true) {
        bytes = null;
        contentType = string.Empty;
        imageInfo = null;
        string resolvedSource = HtmlUrlPolicyEvaluator.ResolveUrl(source, _baseUri, _resourceUrlPolicy);
        // External CSS may already carry a policy-transformed URL. Both aliases
        // identify the used paint even when another transform changes the URL.
        _resources.MarkImageUsed(source);
        _resources.MarkImageUsed(resolvedSource);
        string extension = string.Empty;
        if (_resources.TryGet(source, resolvedSource, out HtmlResolvedResource resolvedResource)) {
            bytes = resolvedResource.EncodedBytes;
            contentType = NormalizeImageContentType(resolvedResource.ContentType);
            extension = OfficeImageInfo.GetDefaultExtension(OfficeImageInfo.FromContentType(contentType));
            imageInfo = resolvedResource.GetImageInfo(extension);
            return bytes.Length != 0;
        } else if (resolvedSource.StartsWith("data:", StringComparison.OrdinalIgnoreCase)
            && HtmlImageDataUri.TryParse(resolvedSource, out HtmlImageDataUri dataUri)) {
            long estimatedBytes;
            try {
                estimatedBytes = dataUri.EstimateDecodedByteCount();
            } catch (FormatException) {
                estimatedBytes = -1L;
            }

            string diagnosticCode = string.Empty;
            string diagnosticDetail = string.Empty;
            bool withinBudget = estimatedBytes >= 0L
                && _resources.CanAcceptInlineResource(estimatedBytes, out diagnosticCode, out diagnosticDetail);
            if (withinBudget && dataUri.TryDecodeBytes(out byte[] decoded)) {
                var inlineResource = new HtmlResolvedResource(decoded, dataUri.MediaType);
                if (_resources.TryAcceptInline(HtmlResourceKind.Image, resolvedSource, inlineResource,
                        out diagnosticCode, out diagnosticDetail)) {
                    bytes = inlineResource.EncodedBytes;
                    contentType = NormalizeImageContentType(inlineResource.ContentType);
                    extension = dataUri.FileExtension;
                } else if (diagnosticCode.Length > 0) {
                    _diagnostics.Add(ComponentName, diagnosticCode,
                        "An image data URI was rejected by the shared resource session.",
                        OfficeDiagnosticSeverity.Warning, sourceDescription, diagnosticDetail, OfficeConversionLossKind.Omission);
                }
            } else if (!withinBudget && diagnosticCode.Length > 0) {
                _diagnostics.Add(ComponentName, diagnosticCode, "An image data URI exceeded the configured operation-wide resource budget.", OfficeDiagnosticSeverity.Warning, sourceDescription, diagnosticDetail, OfficeConversionLossKind.Omission);
            }
        } else if (reportDiagnostics && !string.IsNullOrWhiteSpace(source) && !_resources.WasAttempted(source, resolvedSource)) {
            string code = resolvedSource.Length == 0 ? global::OfficeIMO.OfficeDiagnosticCodes.ImageResourceRejectedByPolicy : HtmlRenderDiagnosticCodes.ExternalImagePending;
            string message = resolvedSource.Length == 0
                ? "An image was rejected before entering the rendered document."
                : "Synchronous rendering does not load external images; use RenderAsync with an application-supplied resolver or provide a data URI.";
            _diagnostics.Add(ComponentName, code, message, OfficeDiagnosticSeverity.Warning, sourceDescription, source, OfficeConversionLossKind.Omission);
        }

        if (bytes == null || bytes.Length == 0) {
            return false;
        }

        if (OfficeImageReader.TryIdentify(bytes, extension, out OfficeImageInfo identified)) {
            imageInfo = identified;
        }

        return true;
    }

    /// <summary>
    /// Like a browser, an image that did not load and has no authored size occupies the space of its
    /// alternative text (or nothing) instead of reserving the 300x150 default object box.
    /// </summary>
    private void ApplyBrokenImageIntrinsicSize(IElement element, HtmlRenderBoxStyle style, bool hasIntrinsicSize, byte[]? bytes,
        ref double intrinsicWidth, ref double intrinsicHeight) {
        if (hasIntrinsicSize || bytes != null && bytes.Length > 0
            || !string.Equals(element.LocalName, "img", StringComparison.OrdinalIgnoreCase)
            || style.ExplicitWidth.HasValue || style.ExplicitHeight.HasValue || style.AspectRatio.HasValue) return;
        string? alternative = HtmlAccessibilitySemantics.IsDecorativeImage(element)
            ? null : HtmlAccessibilitySemantics.GetImageAccessibleName(element);
        string collapsed = string.IsNullOrWhiteSpace(alternative) ? string.Empty : CollapseImageAlternativeText(alternative!);
        if (style.Font.Size == 0D || collapsed.Length == 0) {
            intrinsicWidth = 0.01D;
            intrinsicHeight = 0.01D;
            return;
        }

        string measured = collapsed.Length > 1024 ? collapsed.Substring(0, 1024) : collapsed;
        // The missing-image painter insets text by up to 4px per side; keep room so the text never wraps.
        intrinsicWidth = Math.Ceiling(MeasureText(measured, style.Font, style.FontDescriptor) * 1.02D) + 10D;
        intrinsicHeight = Math.Max(0.01D, style.LineHeight);
    }

    private static string CollapseImageAlternativeText(string value) =>
        string.Join(" ", value.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries));

    private void AddMissingImageAlternativeText(ICollection<HtmlRenderVisual> visuals, string alternativeText,
        double x, double y, double width, double height, HtmlRenderBoxStyle style, string? link, string source,
        int? sourceOrder) {
        double horizontalInset = Math.Min(4D, width / 4D);
        double verticalInset = Math.Min(4D, height / 4D);
        double textWidth = Math.Max(0.01D, width - horizontalInset * 2D);
        double lineHeight = Math.Max(0.01D, style.LineHeight);
        string normalized = CollapseImageAlternativeText(alternativeText);
        _fontUsage?.Observe(normalized, style.Font.FamilyName, style.FontDescriptor);
        // Alternative text can be arbitrarily long, but only a small prefix can paint inside an image.
        // Keep the remainder as one clipped text visual so PDF text extraction retains the full value.
        int wrappedLength = Math.Min(normalized.Length, 1024);
        if (wrappedLength < normalized.Length && char.IsHighSurrogate(normalized[wrappedLength - 1])) wrappedLength--;
        IReadOnlyList<string> lines = WrapTextToWidth(normalized.Substring(0, wrappedLength), textWidth,
            style, softWrap: !style.PreventTextWrapping);
        ChargeLayoutOperations(lines.Count, source);
        var textVisuals = new List<HtmlRenderVisual>(lines.Count + (wrappedLength < normalized.Length ? 1 : 0));
        for (int index = 0; index < lines.Count; index++) {
            if (lines[index].Length == 0) continue;
            AddTextMetricVisual(textVisuals, new HtmlRenderText(
                lines[index],
                x + horizontalInset,
                y + verticalInset + index * lineHeight,
                textWidth,
                lineHeight,
                style.Font,
                style.Color,
                OfficeAlignment.Left,
                lineHeight,
                textVisuals.Count,
                link,
                source,
                "figure-alternative-text",
                null,
                null,
                null,
                false,
                null,
                _nextLogicalTextOrder++,
                style.UnderlineStyle,
                style.StrikethroughStyle,
                style.Baseline,
                style.BaselineLevel,
                style.BaselineScale,
                style.BaselineOffset,
                decorationColor: style.DecorationColor,
                featureSettings: style.TextFeatureSettings,
                fontPalette: style.FontPalette,
                fontDescriptor: style.FontDescriptor) { SemanticSourceOrder = sourceOrder }.SetUnsynthesizedStyles(style.UnsynthesizedStyles));
        }
        if (wrappedLength < normalized.Length) {
            AddTextMetricVisual(textVisuals, new HtmlRenderText(
                normalized.Substring(wrappedLength), x + horizontalInset, y + height + lineHeight,
                textWidth, lineHeight, style.Font, style.Color, OfficeAlignment.Left,
                lineHeight, textVisuals.Count, link, source, "figure-alternative-text",
                layoutY: null, semanticNodeId: null, textAdvanceWidth: null,
                logicalTextOrder: _nextLogicalTextOrder++) { SemanticSourceOrder = sourceOrder });
        }
        if (textVisuals.Count > 0) {
            visuals.Add(new HtmlRenderClipGroup(x, y, width, height, true, true,
                textVisuals, visuals.Count, source + ":alternative-clip"));
        }
    }

    private static string NormalizeImageContentType(string contentType) =>
        OfficeImageInfo.TryNormalizeImageContentType(contentType, out string normalized) ? normalized : contentType.Split(';')[0].Trim();
}
