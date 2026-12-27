using System.Xml.Linq;

namespace OfficeIMO.Drawing;

// Reads a bounded subset of SVG into the shared dependency-free drawing scene.
public static partial class OfficeSvgDrawingReader {
    private static void AddChildren(
        XElement parent,
        OfficeDrawing drawing,
        in SvgPaintContext inherited,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform inheritedTransform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        if (depth > MaximumSvgNestingDepth || !HasStackForSvgLevel()) {
            unsupported++;
            return;
        }
        foreach (XElement element in parent.Elements()) {
            references.CancellationToken.ThrowIfCancellationRequested();
            AddElement(element, drawing, inherited, paintServers, references, inheritedTransform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            if (visited > maximumElements) return;
        }
    }

    /// <summary>The nesting limit suits an ordinary stack. A caller on a small or nearly full one gets fewer levels.</summary>
    private static bool HasStackForSvgLevel() {
#if NET
        return System.Runtime.CompilerServices.RuntimeHelpers.TryEnsureSufficientExecutionStack();
#else
        try {
            System.Runtime.CompilerServices.RuntimeHelpers.EnsureSufficientExecutionStack();
            return true;
        } catch (InsufficientExecutionStackException) {
            return false;
        }
#endif
    }

    private static void AddElement(
        XElement element,
        OfficeDrawing drawing,
        in SvgPaintContext inherited,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform inheritedTransform,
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
        bool suppressElementClip = false) {
        int first = drawing.Elements.Count;
        try {
            AddElementPaint(element, drawing, inherited, paintServers, references, inheritedTransform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported, suppressElementClip);
        } finally {
            if (references.RetainSourceElementIds && element.Attribute("id")?.Value is string id && id.Length != 0) {
                for (int i = first; i < drawing.Elements.Count; i++) drawing.Elements[i].RetainSourceElementId(id);
            }
        }
    }

    // Nested groups and clips recurse through this method, so it only dispatches. Painting lives in separate
    // methods: unoptimized (tier-0) code gives every struct temporary its own stack slot, and a single method
    // holding all of it needed about 16 KB per call, overflowing the stack within the supported nesting depth.
    private static void AddElementPaint(
        XElement element,
        OfficeDrawing drawing,
        in SvgPaintContext inherited,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform inheritedTransform,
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
        bool suppressElementClip = false) {
        visited++;
        if (visited > maximumElements) return;
        // Browsers draw no elements they do not know, such as editor metadata, and no definitions where they stand.
        if (!IsNativeSvgElement(element, references.NativeNamespace)) return;
        string name = element.Name.LocalName;
        if (name is not ("svg" or "g" or "a" or "switch" or "use" or "text" or "image" or "foreignObject" or
            "path" or "rect" or "circle" or "ellipse" or "line" or "polyline" or "polygon")) return;

        string? clipValue = ReadPresentationProperty(element, "clip-path");
        if (name != "svg" && !suppressElementClip && !string.IsNullOrWhiteSpace(clipValue) &&
            !clipValue!.Trim().Equals("none", StringComparison.OrdinalIgnoreCase)) {
            AddClippedElement(element, name, clipValue!, drawing, inherited, paintServers, references, inheritedTransform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            return;
        }

        SvgPaintContext basis = inherited;
        basis.DashPercentageReference = NormalizedSvgDiagonal(drawing.Width, drawing.Height);
        SvgPaintContext style = ResolvePaintContext(element, basis, paintServers, ref unsupported);
        if (!style.Displayed || style.Opacity <= 0D) return;
        if (!style.VisibilityVisible && name is not "g" and not "a" and not "switch" and not "svg" and not "use" and not "text") return;
        OfficeTransform transform = ResolveTransform(element, inheritedTransform, viewX, viewY, ref unsupported);
        if (name == "foreignObject") {
            TryAddForeignObject(
                element,
                drawing,
                style,
                references,
                transform,
                viewX,
                viewY,
                maximumElements,
                ref visited,
                ref unsupported);
            return;
        }
        if (name == "image") {
            if (!TryAddEmbeddedSvgImage(element, drawing, style, references, transform, viewX, viewY,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, ref visited, ref pathCommands, ref unsupported)) unsupported++;
            return;
        }
        if (name == "svg") {
            if (!TryAddNestedSvgViewport(
                    element, drawing, style, paintServers, references, transform, viewX, viewY,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                    ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported)) {
                unsupported++;
            }
            return;
        }
        if (name is "g" or "a" or "switch") {
            AddGroupElement(element, name, drawing, ref style, paintServers, references, transform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            return;
        }
        if (name is "use" or "text") {
            AddReferenceOrTextElement(element, name, drawing, ref style, paintServers, references, transform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            return;
        }

        AddShapeElement(element, name, drawing, ref style, paintServers, references, transform, viewX, viewY,
            maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
            ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
    }

    private static void AddClippedElement(
        XElement element,
        string name,
        string clipValue,
        OfficeDrawing drawing,
        in SvgPaintContext inherited,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform inheritedTransform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        var content = new OfficeDrawing(drawing.Width, drawing.Height);
        content.Fonts.AddRange(drawing.Fonts);
        AddElement(element, content, inherited, paintServers, references, inheritedTransform, viewX, viewY,
            maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
            ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported, suppressElementClip: true);
        OfficeTransform clipTransform = ResolveTransform(element, inheritedTransform, viewX, viewY, ref unsupported);
        if (name == "use" && TryOptionalUseLength(element, "x", drawing.Width, out double clipX) && TryOptionalUseLength(element, "y", drawing.Height, out double clipY))
            clipTransform = OfficeTransform.Translate(clipX, clipY).Then(clipTransform);
        OfficeDrawing? clipped = null;
        // Browsers ignore a clip path that does not exist.
        if (!references.IsMissingLocal(clipValue, "clipPath") && !TryApplySvgClip(content, clipValue!, references, paintServers, clipTransform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth, ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported, out clipped)) {
            unsupported++;
        }
        drawing.AddDrawingForClippedRendering(clipped ?? content, 0D, 0D, null);
    }

    private static void AddGroupElement(
        XElement element,
        string name,
        OfficeDrawing drawing,
        ref SvgPaintContext style,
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
        ref int unsupported) {
        double groupOpacity = style.Opacity;
        style.Opacity = 1D;
        var elementBudget = references.CaptureSurfaceBudget();
        bool hasEffects = TryResolveSvgEffects(
            element,
            drawing.Width,
            drawing.Height,
            drawing.Fonts,
            style,
            paintServers,
            references,
            transform,
            viewX,
            viewY,
            maximumElements,
            maximumViewportDimension,
            maximumViewportPixels,
            depth,
            ref visited,
            ref pathCommands,
            ref pathCommandLimitExceeded,
            ref unsupported,
            out OfficeBlendMode blendMode,
            out OfficeDrawingSoftMask? softMask,
            out bool objectMask,
            out SvgFilterEffect? filterEffect);
        hasEffects |= groupOpacity < 1D;
        bool capturesLink = name == "a";
        if (hasEffects && !references.TryChargeEffectSurfaces(drawing.Width, drawing.Height, softMask != null || objectMask)) {
            references.RestoreSurfaceBudget(elementBudget);
            unsupported++;
            return;
        }
        long chargedTiles = references.NestedPatternTiles;
        OfficeDrawing target = hasEffects || capturesLink ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        if (!ReferenceEquals(target, drawing)) target.Fonts.AddRange(drawing.Fonts);
        if (filterEffect != null) references.EnclosingFilters++;
        if (name == "switch") {
            AddFirstSupportedSwitchChild(element, target, style, paintServers, references, transform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
        } else {
            AddChildren(element, target, style, paintServers, references, transform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
        }
        if (filterEffect != null) references.EnclosingFilters--;
        OfficeDrawing linkContent = target;
        if (hasEffects) {
            long contentTiles = references.NestedPatternTiles - chargedTiles;
            if (objectMask) softMask = ResolveSvgMask(element, target, drawing.Width, drawing.Height, drawing.Fonts, paintServers, references,
                transform, viewX, viewY, maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            bool applied = TryApplySvgFilter(target, filterEffect, references, contentTiles, transform, maximumElements, ref visited, ref unsupported, out target);
            AddSvgFilteredDrawing(drawing, target, applied ? filterEffect : null, blendMode, softMask, groupOpacity);
        } else if (capturesLink) {
            drawing.AddDrawingForClippedRendering(target, 0D, 0D, null);
        }
        if (capturesLink) {
            TryAddSvgLink(element, linkContent, drawing, ref unsupported);
        }
        return;
    }

    private static void AddReferenceOrTextElement(
        XElement element,
        string name,
        OfficeDrawing drawing,
        ref SvgPaintContext style,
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
        ref int unsupported) {
        double groupOpacity = style.Opacity;
        style.Opacity = 1D;
        var elementBudget = references.CaptureSurfaceBudget();
        bool hasEffects = TryResolveSvgEffects(
            element,
            drawing.Width,
            drawing.Height,
            drawing.Fonts,
            style,
            paintServers,
            references,
            transform,
            viewX,
            viewY,
            maximumElements,
            maximumViewportDimension,
            maximumViewportPixels,
            depth,
            ref visited,
            ref pathCommands,
            ref pathCommandLimitExceeded,
            ref unsupported,
            out OfficeBlendMode blendMode,
            out OfficeDrawingSoftMask? softMask,
            out bool objectMask,
            out SvgFilterEffect? filterEffect);
        hasEffects |= groupOpacity < 1D;
        if (hasEffects && !references.TryChargeEffectSurfaces(drawing.Width, drawing.Height, softMask != null || objectMask)) {
            references.RestoreSurfaceBudget(elementBudget);
            unsupported++;
            return;
        }
        long chargedTiles = references.NestedPatternTiles;
        OfficeDrawing target = hasEffects ? new OfficeDrawing(drawing.Width, drawing.Height) : drawing;
        if (hasEffects) target.Fonts.AddRange(drawing.Fonts);
        if (filterEffect != null) references.EnclosingFilters++;
        if (name == "use") {
            AddReferencedElement(element, target, style, paintServers, references, transform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
        } else {
            AddText(
                element,
                target,
                style,
                paintServers,
                references,
                transform,
                viewX,
                viewY,
                maximumElements,
                maximumViewportDimension,
                maximumViewportPixels,
                depth,
                ref visited,
                ref pathCommands,
                ref pathCommandLimitExceeded,
                ref unsupported);
        }
        if (filterEffect != null) references.EnclosingFilters--;
        if (hasEffects) {
            long contentTiles = references.NestedPatternTiles - chargedTiles;
            if (objectMask) softMask = ResolveSvgMask(element, target, drawing.Width, drawing.Height, drawing.Fonts, paintServers, references,
                transform, viewX, viewY, maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            bool applied = TryApplySvgFilter(target, filterEffect, references, contentTiles, transform, maximumElements, ref visited, ref unsupported, out target);
            AddSvgFilteredDrawing(drawing, target, applied ? filterEffect : null, blendMode, softMask, groupOpacity);
        }
        return;
    }

    private static void AddShapeElement(
        XElement element,
        string name,
        OfficeDrawing drawing,
        ref SvgPaintContext style,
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
        ref int unsupported) {
        double shapeOpacity = style.Opacity;
        style.Opacity = 1D;
        XElement geometry = ResolveRelativeShapeLengths(element, style, drawing.Width, drawing.Height);
        OfficeDrawingShape? shape = name switch {
            "rect" => CreateRectangle(geometry, style, viewX, viewY, drawing.Width, drawing.Height, ref unsupported),
            "circle" => CreateCircle(geometry, style, viewX, viewY, drawing.Width, drawing.Height),
            "ellipse" => CreateEllipse(geometry, style, viewX, viewY, drawing.Width, drawing.Height),
            "line" => CreateLine(geometry, style, viewX, viewY, drawing.Width, drawing.Height),
            "polygon" => CreatePolygon(element, style, viewX, viewY, close: true, ref pathCommands, ref pathCommandLimitExceeded, references.MaxGeometryCommands),
            "polyline" => CreatePolygon(element, style, viewX, viewY, close: false, ref pathCommands, ref pathCommandLimitExceeded, references.MaxGeometryCommands),
            "path" => CreatePath(element, style, viewX, viewY, ref pathCommands, ref pathCommandLimitExceeded, references.MaxGeometryCommands),
            _ => null
        };
        if (shape == null) {
            // A shape without geometry has no paint, but an authored filter may still generate some.
            if (ReadPresentationProperty(element, "filter")?.IndexOf("url(", StringComparison.OrdinalIgnoreCase) >= 0 || pathCommandLimitExceeded ||
                !IsUnpaintedSvgGeometry(geometry, name, style, drawing.Width, drawing.Height)) unsupported++;
            return;
        }

        ReplaceBoxPaintOnFlatShape(shape.Shape, ref style, paintServers);
        ScaleDashesToPathLength(element, shape.Shape);
        ApplyDeferredPaint(shape.Shape, style, shape.X, shape.Y, drawing.Width, drawing.Height, viewX, viewY, transform, ref unsupported);

        ApplyTransform(shape, transform);

        var shapeBudget = references.CaptureSurfaceBudget();
        long chargedTiles = references.NestedPatternTiles;
        try {
            var featureBudget = references.CaptureSurfaceBudget();
            bool hasPattern = TryAddSvgPatternFill(
                style.FillPattern,
                style.FillPatternAnchor,
                shape,
                drawing,
                style,
                paintServers,
                references,
                transform,
                viewX,
                viewY,
                maximumElements,
                maximumViewportDimension,
                maximumViewportPixels,
                depth,
                ref visited,
                ref pathCommands,
                ref pathCommandLimitExceeded,
                ref unsupported,
                out OfficeDrawing? patternLayer);
            if (!hasPattern) references.RestoreSurfaceBudget(featureBudget);
            featureBudget = references.CaptureSurfaceBudget();
            bool hasStrokePattern = TryAddSvgPatternStroke(
                style.StrokePattern,
                style.StrokePatternAnchor,
                shape,
                drawing,
                style,
                paintServers,
                references,
                transform,
                viewX,
                viewY,
                maximumElements,
                maximumViewportDimension,
                maximumViewportPixels,
                depth,
                ref visited,
                ref pathCommands,
                ref pathCommandLimitExceeded,
                ref unsupported,
                out OfficeDrawing? strokePatternLayer);
            if (!hasStrokePattern) references.RestoreSurfaceBudget(featureBudget);
            bool hasMarkers = TryAddSvgMarkers(
                element,
                shape,
                drawing,
                style,
                paintServers,
                references,
                transform,
                viewX,
                viewY,
                maximumElements,
                maximumViewportDimension,
                maximumViewportPixels,
                depth,
                ref visited,
                ref pathCommands,
                ref pathCommandLimitExceeded,
                ref unsupported,
                out OfficeDrawing? markerLayer);
            // The mask of the shape is applied once, after its filter.
            long contentTiles = references.NestedPatternTiles - chargedTiles;
            bool hasEffects = TryResolveSvgEffects(
                element,
                drawing.Width,
                drawing.Height,
                drawing.Fonts,
                style,
                paintServers,
                references,
                transform,
                viewX,
                viewY,
                maximumElements,
                maximumViewportDimension,
                maximumViewportPixels,
                depth,
                ref visited,
                ref pathCommands,
                ref pathCommandLimitExceeded,
                ref unsupported,
                out OfficeBlendMode blendMode,
                out OfficeDrawingSoftMask? softMask,
                out bool objectMask,
                out SvgFilterEffect? filterEffect);
            hasEffects |= shapeOpacity < 1D;
            if (hasEffects || hasPattern || hasStrokePattern || hasMarkers || style.PaintOrder != null) {
                if (!references.TryChargeEffectSurfaces(drawing.Width, drawing.Height, softMask != null || objectMask)) {
                    references.RestoreSurfaceBudget(shapeBudget);
                    unsupported++;
                    return;
                }
                var target = new OfficeDrawing(drawing.Width, drawing.Height);
                AddOrderedSvgPaint(target, shape, patternLayer, strokePatternLayer, markerLayer, style.PaintOrder);
                if (objectMask) softMask = ResolveSvgMask(element, target, drawing.Width, drawing.Height, drawing.Fonts, paintServers, references,
                    transform, viewX, viewY, maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                    ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
                bool applied = TryApplySvgFilter(target, filterEffect, references, contentTiles, transform, maximumElements, ref visited, ref unsupported, out target);
                AddSvgFilteredDrawing(drawing, target, applied ? filterEffect : null, blendMode, softMask, shapeOpacity);
            } else {
                drawing.AddShapeForClippedRendering(shape.Shape, shape.X, shape.Y);
            }
        } catch (ArgumentOutOfRangeException) {
            references.RestoreSurfaceBudget(shapeBudget);
            unsupported++;
        }
    }

    private static void AddFirstSupportedSwitchChild(
        XElement element,
        OfficeDrawing drawing,
        in SvgPaintContext inherited,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform inheritedTransform,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        foreach (XElement child in element.Elements()) {
            string childName = child.Name.LocalName;
            if (childName is "title" or "desc" or "metadata" or "defs" or "style"
                or "linearGradient" or "radialGradient" or "pattern" or "stop") {
                continue;
            }
            // Browsers no longer test requiredFeatures. No extension is supported, and pictures use the English text.
            string? languages = child.Attribute("systemLanguage")?.Value;
            if (child.Attribute("requiredExtensions") != null || languages != null &&
                !languages.Split(',').Any(language => language.Trim().StartsWith("en", StringComparison.OrdinalIgnoreCase))) {
                continue;
            }
            if (!IsSupportedSwitchElement(childName)) continue;
            AddElement(child, drawing, inherited, paintServers, references, inheritedTransform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            return;
        }
    }

    private static bool IsSupportedSwitchElement(string name) => name is
        "svg" or "g" or "a" or "switch" or "foreignObject" or "use" or "text"
        or "image" or "rect" or "circle" or "ellipse" or "line" or "polygon" or "polyline" or "path";

}
