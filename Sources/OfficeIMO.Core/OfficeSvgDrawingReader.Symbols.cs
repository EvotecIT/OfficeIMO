using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static void AddReferencedSymbol(
        XElement use,
        XElement symbol,
        OfficeDrawing drawing,
        in SvgPaintContext inheritedStyle,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform inheritedTransform,
        double parentViewX,
        double parentViewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        string? viewBoxText = symbol.Attribute("viewBox")?.Value;
        bool hasViewBox = viewBoxText is not null;
        IReadOnlyList<double> viewBox = Array.Empty<double>();
        if (hasViewBox && (!TryParseNumberList(viewBoxText, out viewBox)
            || viewBox.Count != 4
            || viewBox[2] <= 0D
            || viewBox[3] <= 0D
            || !IsSupportedSvgViewport(viewBox[2], viewBox[3], maximumViewportDimension, maximumViewportPixels))) {
            unsupported++;
            return;
        }

        if (!TrySymbolLength(use, symbol, "width", drawing.Width, out double width)
            || !TrySymbolLength(use, symbol, "height", drawing.Height, out double height)
            || !TryOptionalUseLength(use, "x", drawing.Width, out double x)
            || !TryOptionalUseLength(use, "y", drawing.Height, out double y)
            || width <= 0D
            || height <= 0D
            || !IsSupportedSvgViewport(width, height, maximumViewportDimension, maximumViewportPixels)) {
            unsupported++;
            return;
        }

        SvgAspectAlignment alignment = SvgAspectAlignment.None;
        bool slice = false;
        if (hasViewBox && !TryParsePreserveAspectRatio(
                use.Attribute("preserveAspectRatio")?.Value ?? symbol.Attribute("preserveAspectRatio")?.Value,
                out alignment,
                out slice)) {
            unsupported++;
            return;
        }

        // Without a viewBox, a symbol keeps the viewport's user coordinates: its
        // width/height clip content but do not scale it or apply aspect alignment.
        if (!hasViewBox) viewBox = new[] { 0D, 0D, width, height };

        var symbolBudget = references.CaptureSurfaceBudget();
        if (!references.TryChargeNestedViewport(width, height, viewBox[2], viewBox[3])) {
            unsupported++;
            return;
        }

        var scene = new OfficeDrawing(viewBox[2], viewBox[3]);
        scene.Fonts.AddRange(drawing.Fonts);
        OfficeTransform viewportTransform = ResolveViewportTransform(viewBox[2], viewBox[3], width, height, alignment, slice);
        OfficeTransform placement = OfficeTransform.Translate(x - parentViewX, y - parentViewY).Then(inheritedTransform);
        SvgPaintContext style = ResolvePaintContext(symbol, inheritedStyle, paintServers, ref unsupported);
        style.EnterDrawing(viewportTransform.Then(placement));
        style.DashPercentageReference = NormalizedSvgDiagonal(viewBox[2], viewBox[3]);
        OfficeTransform symbolTransform = ResolveTransform(symbol, OfficeTransform.Identity, viewBox[0], viewBox[1], ref unsupported);
        AddChildren(symbol, scene, style, paintServers, references, symbolTransform, viewBox[0], viewBox[1],
            maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
            ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);

        if (IsSvgOverflowVisible(symbol)) {
            AddOverflowingSvgScene(drawing, scene, viewportTransform.Then(placement), references, maximumViewportDimension, maximumViewportPixels, ref unsupported);
            return;
        }
        OfficeDrawing viewport = FitSvgViewport(scene, width, height, viewportTransform,
            maximumViewportDimension, maximumViewportPixels, ref unsupported, out double additionalSurfacePixels);
        if (!references.TryChargeNestedViewportExpansion(additionalSurfacePixels)) {
            references.RestoreSurfaceBudget(symbolBudget);
            unsupported++;
            return;
        }
        var clipped = new OfficeDrawing(width, height);
        clipped.AddClippedDrawing(viewport, 0D, 0D, OfficeClipPath.Rectangle(width, height));
        drawing.AddEffectDrawing(clipped, placement);
    }

    private static bool IsSvgOverflowVisible(XElement element) {
        string? overflow = ReadPresentationProperty(element, "overflow")?.Trim();
        return overflow != null && (overflow.Equals("visible", StringComparison.OrdinalIgnoreCase) || overflow.Equals("auto", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Adds content that may leave its own viewport, so only the containing drawing clips it.</summary>
    private static void AddOverflowingSvgScene(OfficeDrawing drawing, OfficeDrawing scene, OfficeTransform transform, SvgElementReferenceRegistry references,
        double maximumDimension, double maximumPixels, ref int unsupported) {
        if (HasOverflowingLocalGeometry(scene) && transform.TryInvert(out OfficeTransform inverse)) {
            var visible = inverse.TransformRectangleBounds(0D, 0D, drawing.Width, drawing.Height);
            double before = scene.MeasureRetainedViewportSurfacePixels();
            if (scene.TryExpandViewportCanvas(visible.Left, visible.Top, visible.Right, visible.Bottom, maximumDimension, maximumPixels,
                    out OfficeDrawing expanded, out double left, out double top)
                && references.TryChargeNestedViewportExpansion(expanded.MeasureRetainedViewportSurfacePixels() - before)) {
                scene = expanded;
                transform = OfficeTransform.Translate(left, top).Then(transform);
            } else {
                unsupported++;
            }
        }
        drawing.AddEffectDrawing(scene, transform);
    }

    private static OfficeTransform ResolveViewportTransform(
        double viewWidth,
        double viewHeight,
        double viewportWidth,
        double viewportHeight,
        SvgAspectAlignment alignment,
        bool slice) {
        if (alignment == SvgAspectAlignment.None) {
            return OfficeTransform.Scale(viewportWidth / viewWidth, viewportHeight / viewHeight);
        }

        double scale = slice
            ? Math.Max(viewportWidth / viewWidth, viewportHeight / viewHeight)
            : Math.Min(viewportWidth / viewWidth, viewportHeight / viewHeight);
        double remainingX = viewportWidth - (viewWidth * scale);
        double remainingY = viewportHeight - (viewHeight * scale);
        ResolveAlignmentFactors(alignment, out double alignX, out double alignY);
        return OfficeTransform.Scale(scale, scale)
            .Then(OfficeTransform.Translate(remainingX * alignX, remainingY * alignY));
    }

    private static bool TrySymbolLength(XElement use, XElement symbol, string name, double fallback, out double value) {
        string? text = use.Attribute(name)?.Value ?? symbol.Attribute(name)?.Value;
        // Without a size, a symbol fills the viewport that contains it.
        if (string.IsNullOrWhiteSpace(text) || text!.Trim().Equals("auto", StringComparison.OrdinalIgnoreCase)) {
            value = fallback;
            return true;
        }
        return TryViewportLength(text, fallback, out value, out _);
    }

    private static bool TryParsePreserveAspectRatio(string? value, out SvgAspectAlignment alignment, out bool slice) {
        alignment = SvgAspectAlignment.XMidYMid;
        slice = false;
        if (string.IsNullOrWhiteSpace(value)) return true;

        if (ContainsNonSvgCssWhitespace(value!)) return false;
        string[] parts = value!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        int index = parts.Length > 0 && parts[0].Equals("defer", StringComparison.Ordinal) ? 1 : 0;
        if (index >= parts.Length || !TryParseAspectAlignment(parts[index++], out alignment)) return false;
        if (alignment == SvgAspectAlignment.None) {
            if (index == parts.Length) return true;
            return index + 1 == parts.Length &&
                (parts[index].Equals("meet", StringComparison.Ordinal) ||
                 parts[index].Equals("slice", StringComparison.Ordinal));
        }
        if (index == parts.Length) return true;
        if (index + 1 != parts.Length) return false;
        if (parts[index].Equals("meet", StringComparison.Ordinal)) return true;
        if (!parts[index].Equals("slice", StringComparison.Ordinal)) return false;
        slice = true;
        return true;
    }

    private static bool TryParseAspectAlignment(string value, out SvgAspectAlignment alignment) {
        switch (value) {
            case "none": alignment = SvgAspectAlignment.None; return true;
            case "xMinYMin": alignment = SvgAspectAlignment.XMinYMin; return true;
            case "xMidYMin": alignment = SvgAspectAlignment.XMidYMin; return true;
            case "xMaxYMin": alignment = SvgAspectAlignment.XMaxYMin; return true;
            case "xMinYMid": alignment = SvgAspectAlignment.XMinYMid; return true;
            case "xMidYMid": alignment = SvgAspectAlignment.XMidYMid; return true;
            case "xMaxYMid": alignment = SvgAspectAlignment.XMaxYMid; return true;
            case "xMinYMax": alignment = SvgAspectAlignment.XMinYMax; return true;
            case "xMidYMax": alignment = SvgAspectAlignment.XMidYMax; return true;
            case "xMaxYMax": alignment = SvgAspectAlignment.XMaxYMax; return true;
            default:
                alignment = default;
                return false;
        }
    }

    private static void ResolveAlignmentFactors(SvgAspectAlignment alignment, out double x, out double y) {
        x = alignment is SvgAspectAlignment.XMinYMin or SvgAspectAlignment.XMinYMid or SvgAspectAlignment.XMinYMax ? 0D
            : alignment is SvgAspectAlignment.XMaxYMin or SvgAspectAlignment.XMaxYMid or SvgAspectAlignment.XMaxYMax ? 1D
            : 0.5D;
        y = alignment is SvgAspectAlignment.XMinYMin or SvgAspectAlignment.XMidYMin or SvgAspectAlignment.XMaxYMin ? 0D
            : alignment is SvgAspectAlignment.XMinYMax or SvgAspectAlignment.XMidYMax or SvgAspectAlignment.XMaxYMax ? 1D
            : 0.5D;
    }

    private enum SvgAspectAlignment {
        None,
        XMinYMin,
        XMidYMin,
        XMaxYMin,
        XMinYMid,
        XMidYMid,
        XMaxYMid,
        XMinYMax,
        XMidYMax,
        XMaxYMax
    }
}
