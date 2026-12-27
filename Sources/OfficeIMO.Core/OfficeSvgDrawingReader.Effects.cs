using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static void AddSvgFilteredDrawing(OfficeDrawing drawing, OfficeDrawing filtered,
        SvgFilterEffect? filter, OfficeBlendMode blend, OfficeDrawingSoftMask? mask, double opacity = 1D) {
        // A managed graph already has its own filter-region clip. An identity
        // effect surface would prematurely clip it to the SVG viewport before
        // an enclosing graph can sample or translate the outside paint.
        if (filter?.UsedGraph == true && blend == OfficeBlendMode.Normal && mask == null && opacity >= 1D) {
            drawing.AddDrawingForClippedRendering(filtered, 0D, 0D, null);
        } else if (filter?.UsedGraph == true && filtered.Elements.Count == 1 && filtered.Elements[0] is OfficeDrawingGroup region) {
            if (region.ClipPath.Kind == OfficeClipPathKind.Empty) {
                drawing.AddDrawingForClippedRendering(filtered, 0D, 0D, null);
                return;
            }
            // Real blend/mask effects still require an offscreen surface. Size it
            // to the graph's paint region, not the unrelated containing viewport.
            var local = new OfficeDrawing(region.ClipPath.Width, region.ClipPath.Height);
            local.AddDrawingForClippedRendering(filtered, -region.X, -region.Y, null);
            if (mask != null) {
                var localMask = new OfficeDrawing(local.Width, local.Height);
                localMask.AddDrawingForClippedRendering(mask.InnerDrawing, -region.X, -region.Y, null);
                mask = new OfficeDrawingSoftMask(localMask, mask.Mode);
            }
            drawing.AddEffectDrawing(local, OfficeTransform.Translate(region.X, region.Y), blend, mask, opacity);
            ((OfficeDrawingEffectGroup)drawing.Elements[drawing.Elements.Count - 1]).UnfilteredGeometryBounds = region.UnfilteredGeometryBounds;
        } else {
            drawing.AddEffectDrawing(filtered, OfficeTransform.Identity, blend, mask, opacity);
        }
    }

    private static bool TryResolveSvgEffects(
        XElement element,
        double width,
        double height,
        OfficeFontFaceCollection fonts,
        in SvgPaintContext inheritedStyle,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported,
        out OfficeBlendMode blendMode,
        out OfficeDrawingSoftMask? softMask,
        out bool objectMask,
        out SvgFilterEffect? filterEffect) {
        blendMode = OfficeBlendMode.Normal;
        softMask = null;
        objectMask = false;
        filterEffect = null;
        bool hasEffects = false;
        if (inheritedStyle.ClipContent) return false;

        string? blendValue = ReadPresentationProperty(element, "mix-blend-mode", styleOnly: true);
        if (!string.IsNullOrWhiteSpace(blendValue)) {
            if (!TryParseBlendMode(blendValue!, out blendMode)) {
                hasEffects = true;
                unsupported++;
            } else if (blendMode != OfficeBlendMode.Normal) {
                hasEffects = true;
                references.UsesBlending = true;
            }
        }
        hasEffects |= ReadPresentationProperty(element, "isolation", styleOnly: true)?.Trim().Equals("isolate", StringComparison.OrdinalIgnoreCase) == true;

        string? filterValue = ReadPresentationProperty(element, "filter");
        if (!string.IsNullOrWhiteSpace(filterValue)
            && !filterValue!.Trim().Equals("none", StringComparison.OrdinalIgnoreCase)) {
            int missing = 0, elements = visited, commands = pathCommands;
            bool exceeded = pathCommandLimitExceeded;
            bool resolved = TryResolveSvgFilter(filterValue!, references, inheritedStyle, ResolveImage, ref missing, out filterEffect);
            visited = elements;
            pathCommands = commands;
            pathCommandLimitExceeded = exceeded;
            unsupported += missing;
            if (resolved) {
                foreach (SvgFilterGraph graph in filterEffect?.Graphs ?? Array.Empty<SvgFilterGraph>()) {
                    graph.ViewX = viewX;
                    graph.ViewY = viewY;
                }
                // A zero-alpha shadow leaves the source unchanged. Omitting it
                // avoids retaining sample and wrapper scenes that never render.
                if (filterEffect?.Kind == SvgFilterEffectKind.DropShadow && filterEffect.Opacity <= 0D) {
                    filterEffect = null;
                } else {
                    hasEffects = true;
                }
            } else if (!references.IsMissingLocal(filterValue, "filter")) {
                unsupported++;
            }

            // An image step shows a picture of its own or an element of the document as a use element would.
            bool ResolveImage(XElement image, SvgFilterNode node) {
                string? href = (image.Attribute("href") ?? image.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == "href"))?.Value.Trim();
                if (string.IsNullOrEmpty(href)) return true;
                if (href![0] == '#') {
                    var content = new OfficeDrawing(width, height);
                    content.Fonts.AddRange(fonts);
                    var use = new XElement(image.Name.Namespace + "use", new XAttribute("href", href));
                    int before = missing;
                    SvgPaintContext imageStyle = SvgPaintContext.CreateDefault(paintServers.DefaultFontFamily);
                    imageStyle.RootFontSize = paintServers.RootFontSize;
                    imageStyle.DashPercentageReference = paintServers.ViewDiagonal;
                    AddElement(use, content, imageStyle, paintServers, references, transform, viewX, viewY,
                        maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                        ref elements, ref commands, ref exceeded, ref missing);
                    node.Content = content;
                    return true;
                }
                if (!TryDecodeEmbeddedRasterImage(href, out byte[] bytes, out string contentType, out OfficeImageInfo info) || info.Width <= 0 || info.Height <= 0 ||
                    !references.TryChargeEmbeddedImage(1D, 1D, info.Width, info.Height, 1D)) return false;
                node.Image = new OfficeDrawing(info.Width, info.Height);
                node.Image.AddImage(bytes, contentType, new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, info.Width, info.Height)));
                return true;
            }
        }

        string? maskValue = ReadPresentationProperty(element, "mask");
        if (string.IsNullOrWhiteSpace(maskValue) || maskValue!.Trim().Equals("none", StringComparison.OrdinalIgnoreCase)) {
            return hasEffects;
        }

        hasEffects = true;
        if (UsesObjectMaskUnits(maskValue, references)) {
            // The mask depends on the size of the element, which is known only once its content is drawn.
            objectMask = true;
            return true;
        }
        softMask = ResolveSvgMask(element, null, width, height, fonts, paintServers, references, transform, viewX, viewY,
            maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
            ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
        return true;
    }

    private static bool TryResolveSvgFilter(
        string filterValue,
        SvgElementReferenceRegistry references,
        in SvgPaintContext style,
        Func<XElement, SvgFilterNode, bool> resolveImage,
        ref int unsupported,
        out SvgFilterEffect? effect) {
        effect = null;
        if (!TrySplitSvgFilterFunctions(filterValue, out List<(string Name, string Arguments)> functions)) return false;
        var graphs = new List<SvgFilterGraph>();
        foreach ((string name, string arguments) in functions) {
            SvgFilterGraph? graph;
            if (name != "url") {
                graph = ParseSvgFilterFunction(name, arguments, style);
            } else {
                if (!references.TryEnterLocal("url(" + arguments + ")", out string filterId, out XElement? filterElement)) {
                    // A missing filter leaves out its step of the list.
                    if (functions.Count == 1) return false;
                    unsupported++;
                    continue;
                }
                try {
                    if (filterElement == null || filterElement.Name.LocalName != "filter") return false;
                    graph = ParseSvgFilterGraph(filterElement, style, resolveImage, ref unsupported);
                    if (functions.Count == 1) TryParseVectorFilter(filterElement, out effect);
                } finally {
                    references.Exit(filterId);
                }
            }
            if (graph == null) return false;
            graphs.Add(graph);
        }
        // Several filters follow each other, so only the last one can leave the element as it is.
        effect ??= new SvgFilterEffect();
        effect.Graphs = graphs;
        return true;
    }

    /// <summary>
    /// A filter that only moves the element or adds a shadow without blur stays vector paint. With blur, copies of the
    /// element stand in for it when its text or links keep it from becoming a picture.
    /// </summary>
    private static bool TryParseVectorFilter(XElement filterElement, out SvgFilterEffect? effect) {
        effect = null;
        List<XElement> primitives = filterElement.Elements().Where(child => child.Name.LocalName.StartsWith("fe", StringComparison.Ordinal)).ToList();
        if (primitives.Count is 0 or > 2 || primitives.Any(HasUnsupportedFilterRouting)
            || primitives.Any(primitive => FilterLength(primitive, "x") != null || FilterLength(primitive, "y") != null
                || FilterLength(primitive, "width") != null || FilterLength(primitive, "height") != null)
            || filterElement.Attribute("primitiveUnits")?.Value.Trim() == "objectBoundingBox") return false;
        if (primitives.Count == 1 && primitives[0].Name.LocalName == "feDropShadow") return TryParseDropShadowFilter(primitives[0], out effect);
        double blur = 0D;
        double offsetX = 0D;
        double offsetY = 0D;
        bool hasBlur = false;
        bool hasOffset = false;
        foreach (XElement primitive in primitives) {
            string name = primitive.Name.LocalName;
            if (name == "feGaussianBlur") {
                if (hasBlur || hasOffset || !TryParseStdDeviation(primitive.Attribute("stdDeviation")?.Value, out blur)) return false;
                hasBlur = true;
            } else if (name == "feOffset") {
                if (hasOffset
                    || !TryParseFiniteNumber(primitive.Attribute("dx")?.Value, 0D, out offsetX)
                    || !TryParseFiniteNumber(primitive.Attribute("dy")?.Value, 0D, out offsetY)) return false;
                hasOffset = true;
            } else {
                return false;
            }
        }
        effect = new SvgFilterEffect(
            hasBlur ? SvgFilterEffectKind.GaussianBlur : SvgFilterEffectKind.Offset,
            offsetX,
            offsetY,
            blur,
            OfficeColor.Black,
            1D);
        return true;
    }

    private static bool TryParseDropShadowFilter(XElement primitive, out SvgFilterEffect? effect) {
        effect = null;
        string? standardDeviation = primitive.Attribute("stdDeviation")?.Value;
        if (HasUnsupportedFilterRouting(primitive)
            || !TryParseFiniteNumber(primitive.Attribute("dx")?.Value, 2D, out double offsetX)
            || !TryParseFiniteNumber(primitive.Attribute("dy")?.Value, 2D, out double offsetY)
            || !TryParseStdDeviation(standardDeviation, out double blur)) return false;
        if (string.IsNullOrWhiteSpace(standardDeviation)) blur = 2D;

        string colorValue = ReadPresentationProperty(primitive, "flood-color") ?? "black";
        if (!OfficeColor.TryParse(colorValue, OfficeColorSyntax.Css, out OfficeColor color)) return false;
        if (!TryParseFiniteNumber(ReadPresentationProperty(primitive, "flood-opacity"), 1D, out double opacity)
            || opacity < 0D || opacity > 1D) return false;
        opacity *= color.A / 255D;
        effect = new SvgFilterEffect(
            SvgFilterEffectKind.DropShadow,
            offsetX,
            offsetY,
            blur,
            OfficeColor.FromRgb(color.R, color.G, color.B),
            opacity);
        return true;
    }

    private static bool HasUnsupportedFilterRouting(XElement primitive) =>
        primitive.Attribute("in") != null
        || primitive.Attribute("in2") != null
        || primitive.Attribute("result") != null;

    private static bool TryParseStdDeviation(string? value, out double deviation) {
        deviation = 0D;
        if (string.IsNullOrWhiteSpace(value)) return true;
        if (!TryParseNumberList(value, out IReadOnlyList<double> values)
            || values.Count is < 1 or > 2
            || values.Any(number => number < 0D || double.IsNaN(number) || double.IsInfinity(number))) return false;
        deviation = values.Max();
        return true;
    }

    private static bool TryParseFiniteNumber(string? value, double fallback, out double result) {
        result = fallback;
        if (string.IsNullOrWhiteSpace(value)) return true;
        return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out result)
            && !double.IsNaN(result)
            && !double.IsInfinity(result);
    }

    private static bool TryApplySvgFilter(
        OfficeDrawing source,
        SvgFilterEffect? effect,
        SvgElementReferenceRegistry references,
        long contentTiles,
        OfficeTransform transform,
        int maximumElements,
        ref int visited,
        ref int unsupported,
        out OfficeDrawing result) {
        result = source;
        if (effect == null) return true;
        effect.UsedGraph = false;
        bool vector = effect.Kind != SvgFilterEffectKind.Graph;
        if (!vector || effect.BlurRadius > 0D || effect.Graphs.Any(graph => !ReferenceEquals(graph, graph.ForSource(source)))) {
            if (TryApplySvgFilterGraphs(source, effect.Graphs, references, transform, out result)) {
                effect.UsedGraph = true;
                return true;
            }
            result = source;
            if (!vector) {
                unsupported++;
                return false;
            }
        }
        if (effect.Kind == SvgFilterEffectKind.DropShadow && ContainsUntintableFilterPaint(source)) {
            unsupported++;
            return false;
        }

        IReadOnlyList<OfficePoint> samples = CreateSvgFilterSamples(effect.BlurRadius);
        int sourceElements = CountDrawingElements(source, maximumElements);
        int copyCount = effect.Kind == SvgFilterEffectKind.DropShadow ? samples.Count
            : effect.Kind == SvgFilterEffectKind.GaussianBlur ? samples.Count - 1
            : 0;
        long additionalElements = (long)sourceElements * copyCount;
        if (additionalElements > maximumElements - visited) {
            unsupported++;
            return false;
        }
        // Every blur sample paints the nested patterns of the source again.
        var filterBudget = references.CaptureSurfaceBudget();
        if (!references.TryChargeNestedPatternTileCopies(contentTiles, copyCount)) {
            unsupported++;
            return false;
        }
        // The caller already reserves the outer effect drawing surface.
        int surfaceCount = effect.Kind == SvgFilterEffectKind.Offset ? 1
            : samples.Count + (effect.Kind == SvgFilterEffectKind.DropShadow ? 2 : 1);
        if (!references.TryChargeIntermediateSurface(source.Width, source.Height, surfaceCount)) {
            references.RestoreSurfaceBudget(filterBudget);
            unsupported++;
            return false;
        }
        visited += (int)additionalElements;

        var filtered = new OfficeDrawing(source.Width, source.Height);
        filtered.Fonts.AddRange(source.Fonts);
        if (effect.Kind == SvgFilterEffectKind.Offset) {
            OfficePoint offset = TransformSvgEffectVector(transform, effect.OffsetX, effect.OffsetY);
            filtered.AddEffectDrawing(source, OfficeTransform.Translate(offset.X, offset.Y));
        } else {
            OfficeDrawing paint = source.Clone();
            if (effect.Kind == SvgFilterEffectKind.DropShadow) paint.ApplyColorTint(effect.Color);
            var blurred = new OfficeDrawing(source.Width, source.Height);
            blurred.Fonts.AddRange(source.Fonts);
            for (int sampleIndex = 0; sampleIndex < samples.Count; sampleIndex++) {
                OfficePoint sample = samples[sampleIndex];
                OfficePoint offset = TransformSvgEffectVector(
                    transform,
                    effect.OffsetX + sample.X,
                    effect.OffsetY + sample.Y);
                blurred.AddEffectDrawing(
                    paint,
                    OfficeTransform.Translate(offset.X, offset.Y),
                    ResolveSvgFilterSampleOpacity(effect.Opacity, samples.Count, sampleIndex));
            }
            filtered.AddEffectDrawing(blurred, OfficeTransform.Identity);
            if (effect.Kind == SvgFilterEffectKind.DropShadow) {
                filtered.AddEffectDrawing(source, OfficeTransform.Identity);
            }
        }
        if (TryGetSvgFilterGeometryBounds(source.Elements, out SvgInteractiveBounds geometry)) {
            foreach (OfficeDrawingElement element in filtered.Elements) {
                if (element is OfficeDrawingEffectGroup group && group.Transform.TryInvert(out OfficeTransform inverse)) {
                    SvgInteractiveBounds local = geometry.Transform(inverse);
                    group.UnfilteredGeometryBounds = (local.Left, local.Top, local.Right, local.Bottom);
                }
            }
        }
        result = ClipToSvgFilterRegion(source, filtered, effect, transform);
        return true;
    }

    /// <summary>Clips vector paint of a filter to the filter region when it leaves it.</summary>
    private static OfficeDrawing ClipToSvgFilterRegion(OfficeDrawing source, OfficeDrawing filtered, SvgFilterEffect effect, OfficeTransform transform) {
        if (effect.Graphs.Count != 1 || effect.Graphs[0].Unbounded || !transform.TryInvert(out OfficeTransform inverse)) return filtered;
        bool hasGeometry = TryGetSvgFilterGeometryBounds(source.Elements, out SvgInteractiveBounds geometry);
        if (!TryResolveFilterRegion(effect.Graphs[0], source, inverse, hasGeometry, out _, out SvgInteractiveBounds region)) return filtered;
        if (region.Right <= region.Left || region.Bottom <= region.Top) return CreateEmptySvgFilterResult(source, geometry);
        if (!TryMeasureFilterPaint(filtered, inverse, out SvgInteractiveBounds painted)
            || painted.Left >= region.Left && painted.Top >= region.Top && painted.Right <= region.Right && painted.Bottom <= region.Bottom) return filtered;
        OfficeDrawing clipped = ClipMaskToRegion(filtered, region.Left, region.Top, region.Right - region.Left, region.Bottom - region.Top, transform);
        if (hasGeometry && clipped.Elements.Count == 1 && clipped.Elements[0] is OfficeDrawingGroup group) {
            group.UnfilteredGeometryBounds = (geometry.Left - group.X, geometry.Top - group.Y, geometry.Right - group.X, geometry.Bottom - group.Y);
        }
        return clipped;
    }

    private static bool TryApplySvgFilterGraphs(OfficeDrawing source, IReadOnlyList<SvgFilterGraph> graphs,
        SvgElementReferenceRegistry references, OfficeTransform transform, out OfficeDrawing result) {
        result = source;
        foreach (SvgFilterGraph graph in graphs) {
            if (!TryApplySvgFilterGraph(result, graph, references, transform, out result)) return false;
        }
        return true;
    }

    private static OfficePoint TransformSvgEffectVector(OfficeTransform transform, double x, double y) =>
        new OfficePoint(
            transform.M11 * x + transform.M21 * y,
            transform.M12 * x + transform.M22 * y);

    private static IReadOnlyList<OfficePoint> CreateSvgFilterSamples(double blurRadius) {
        if (blurRadius <= 0.0001D) return new[] { new OfficePoint(0D, 0D) };
        double radius = blurRadius * 1.3D;
        double diagonal = radius * 0.7071067811865476D;
        return new[] {
            new OfficePoint(0D, 0D),
            new OfficePoint(radius, 0D),
            new OfficePoint(-radius, 0D),
            new OfficePoint(0D, radius),
            new OfficePoint(0D, -radius),
            new OfficePoint(diagonal, diagonal),
            new OfficePoint(diagonal, -diagonal),
            new OfficePoint(-diagonal, diagonal),
            new OfficePoint(-diagonal, -diagonal)
        };
    }

    private static int CountDrawingElements(OfficeDrawing drawing, int limit) {
        int count = 0;
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (++count >= limit) return limit;
            OfficeDrawing? child = element is OfficeDrawingGroup group ? group.InnerDrawing
                : element is OfficeDrawingEffectGroup effectGroup ? effectGroup.InnerDrawing
                : null;
            if (child == null) continue;
            count += CountDrawingElements(child, limit - count);
            if (count >= limit) return limit;
        }
        return count;
    }

    private static bool ContainsUntintableFilterPaint(OfficeDrawing drawing) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingImage or OfficeDrawingImagePattern) return true;
            OfficeDrawing? child = element is OfficeDrawingGroup group ? group.InnerDrawing
                : element is OfficeDrawingEffectGroup effectGroup ? effectGroup.InnerDrawing
                : null;
            if (child != null && ContainsUntintableFilterPaint(child)) return true;
        }
        return false;
    }

    private static double ResolveSvgFilterSampleOpacity(double opacity, int sampleCount, int sampleIndex) {
        if (sampleCount <= 1) return opacity;
        return Math.Max(0D, Math.Min(1D, opacity * (sampleIndex == 0 ? 0.7D : 0.18D)));
    }

    private enum SvgFilterEffectKind {
        DropShadow,
        GaussianBlur,
        Offset,
        Graph
    }

    private sealed class SvgFilterEffect {
        internal SvgFilterEffect() => Kind = SvgFilterEffectKind.Graph;

        internal SvgFilterEffect(
            SvgFilterEffectKind kind,
            double offsetX,
            double offsetY,
            double blurRadius,
            OfficeColor color,
            double opacity) {
            Kind = kind;
            OffsetX = offsetX;
            OffsetY = offsetY;
            BlurRadius = blurRadius;
            Color = color;
            Opacity = opacity;
        }

        internal SvgFilterEffectKind Kind { get; }
        /// <summary>The filters of the list in their order.</summary>
        internal IReadOnlyList<SvgFilterGraph> Graphs { get; set; } = Array.Empty<SvgFilterGraph>();
        /// <summary>Whether the last use painted the pixel graph rather than the vector stand-in.</summary>
        internal bool UsedGraph { get; set; }
        internal double OffsetX { get; }
        internal double OffsetY { get; }
        internal double BlurRadius { get; }
        internal OfficeColor Color { get; }
        internal double Opacity { get; }
    }

    private static SvgPaintContext ResolveDefinitionPaintContext(
        XElement definition,
        SvgPaintServerRegistry paintServers,
        ref int unsupported) {
        SvgPaintContext context = SvgPaintContext.CreateDefault(paintServers.DefaultFontFamily);
        context.RootFontSize = paintServers.InitialFontSize;
        context.DashPercentageReference = paintServers.ViewDiagonal;
        foreach (XElement ancestor in definition.Ancestors().Reverse()) {
            context = ResolvePaintContext(ancestor, context, paintServers, ref unsupported);
            context.RootFontSize = paintServers.RootFontSize;
        }
        // Opacity is not inherited: it applies to what an ancestor shows, and definitions are shown elsewhere.
        context.Opacity = 1D;
        return ResolvePaintContext(definition, context, paintServers, ref unsupported);
    }

    private static OfficeDrawing ClipMaskToRegion(
        OfficeDrawing content,
        double regionX,
        double regionY,
        double regionWidth,
        double regionHeight,
        OfficeTransform transform) {
        var region = new List<OfficePoint>(4) {
            transform.TransformPoint(new OfficePoint(regionX, regionY)),
            transform.TransformPoint(new OfficePoint(regionX + regionWidth, regionY)),
            transform.TransformPoint(new OfficePoint(regionX + regionWidth, regionY + regionHeight)),
            transform.TransformPoint(new OfficePoint(regionX, regionY + regionHeight))
        };

        double left = double.MaxValue;
        double top = double.MaxValue;
        double right = double.MinValue;
        double bottom = double.MinValue;
        var commands = new List<OfficePathCommand>(region.Count + 1);
        for (int index = 0; index < region.Count; index++) {
            OfficePoint point = region[index];
            left = Math.Min(left, point.X);
            top = Math.Min(top, point.Y);
            right = Math.Max(right, point.X);
            bottom = Math.Max(bottom, point.Y);
            commands.Add(index == 0
                ? OfficePathCommand.MoveTo(point)
                : OfficePathCommand.LineTo(point));
        }
        if (right - left <= 0.000001D || bottom - top <= 0.000001D) {
            return new OfficeDrawing(content.Width, content.Height);
        }
        commands.Add(OfficePathCommand.Close());

        var clipped = new OfficeDrawing(content.Width, content.Height);
        clipped.AddClippedDrawingForRendering(
            content,
            left,
            top,
            OfficeClipPath.Path(commands),
            -left,
            -top);
        return clipped;
    }

    private static string? ReadPresentationProperty(XElement element, string propertyName, bool styleOnly = false) {
        // Some properties work only in a style, not as an attribute of their own.
        string? value = styleOnly ? null : element.Attribute(propertyName)?.Value;
        if (value != null && !HasSvgCssCommentInsideUnquotedUrl(value)) value = RemoveSvgCssComments(value);
        string? style = element.Attribute("style")?.Value;
        if (string.IsNullOrWhiteSpace(style)) return value;
        int selectedPriority = -1;
        string styleText = style!;
        string normalizedStyle = HasSvgCssCommentInsideUnquotedUrl(styleText) ? styleText : RemoveSvgCssComments(styleText);
        foreach (string declaration in normalizedStyle.Split(';')) {
            int colon = declaration.IndexOf(':');
            if (colon <= 0 || !declaration.Substring(0, colon).Trim().Equals(propertyName, StringComparison.OrdinalIgnoreCase)) continue;
            string candidate = NormalizeInlineStyleValue(declaration.Substring(colon + 1), out int priority);
            if (priority < selectedPriority) continue;
            value = candidate;
            selectedPriority = priority;
        }
        return value;
    }

    private static string NormalizeInlineStyleValue(string value, out int priority) {
        string normalized = value.Trim();
        priority = 0;
        int priorityStart = normalized.LastIndexOf('!');
        if (priorityStart < 0) return normalized;
        if (!IsCssImportantPriority(normalized, priorityStart + 1)) {
            if (HasPotentialSvgUrlFunction(normalized)) priority = 2;
            return normalized;
        }
        priority = 1;
        return normalized.Substring(0, priorityStart).TrimEnd();
    }

    private static bool IsCssImportantPriority(string value, int start) {
        int index = start;
        SkipCssWhitespaceAndComments(value, ref index);
        const string important = "important";
        if (index + important.Length > value.Length
            || !value.Substring(index, important.Length).Equals(important, StringComparison.OrdinalIgnoreCase)) return false;
        index += important.Length;
        SkipCssWhitespaceAndComments(value, ref index);
        return index == value.Length;
    }

    private static void SkipCssWhitespaceAndComments(string value, ref int index) {
        while (index < value.Length) {
            if (char.IsWhiteSpace(value[index])) {
                index++;
                continue;
            }
            if (index + 1 >= value.Length || value[index] != '/' || value[index + 1] != '*') return;
            int commentEnd = value.IndexOf("*/", index + 2, StringComparison.Ordinal);
            if (commentEnd < 0) {
                index = value.Length;
                return;
            }
            index = commentEnd + 2;
        }
    }

    private static bool TryParseBlendMode(string value, out OfficeBlendMode mode) {
        switch (value.Trim().ToLowerInvariant()) {
            case "normal": mode = OfficeBlendMode.Normal; return true;
            case "multiply": mode = OfficeBlendMode.Multiply; return true;
            case "screen": mode = OfficeBlendMode.Screen; return true;
            case "overlay": mode = OfficeBlendMode.Overlay; return true;
            case "darken": mode = OfficeBlendMode.Darken; return true;
            case "lighten": mode = OfficeBlendMode.Lighten; return true;
            case "color-dodge": mode = OfficeBlendMode.ColorDodge; return true;
            case "color-burn": mode = OfficeBlendMode.ColorBurn; return true;
            case "hard-light": mode = OfficeBlendMode.HardLight; return true;
            case "soft-light": mode = OfficeBlendMode.SoftLight; return true;
            case "difference": mode = OfficeBlendMode.Difference; return true;
            case "exclusion": mode = OfficeBlendMode.Exclusion; return true;
            case "hue": mode = OfficeBlendMode.Hue; return true;
            case "saturation": mode = OfficeBlendMode.Saturation; return true;
            case "color": mode = OfficeBlendMode.Color; return true;
            case "luminosity": mode = OfficeBlendMode.Luminosity; return true;
            default: mode = OfficeBlendMode.Normal; return false;
        }
    }
}
