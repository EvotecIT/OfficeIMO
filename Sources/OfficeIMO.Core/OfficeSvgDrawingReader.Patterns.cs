using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int MaximumSvgPatternTiles = 16384;

    private static bool TryAddSvgPatternFill(
        XElement? pattern,
        SvgPaintAnchor? anchor,
        OfficeDrawingShape shape,
        OfficeDrawing drawing,
        in SvgPaintContext style,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform elementTransform,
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
        out OfficeDrawing? patternLayer) {
        patternLayer = null;
        if (pattern == null) return false;
        if (style.Opacity <= 0D || style.FillOpacity <= 0D) {
            ClearShapeFill(shape.Shape);
            return false;
        }
        IReadOnlyList<XElement> chain = paintServers.GetReferenceChain(pattern);
        if (!TryResolveSvgPatternGeometry(paintServers, chain, shape, anchor, elementTransform, drawing.Width, drawing.Height, viewX, viewY,
                out double originX, out double originY, out double tileWidth, out double tileHeight,
                out OfficeTransform patternTransform, out OfficeTransform contentTransform, out (double Width, double Height)? contentViewport)) {
            unsupported++;
            ClearShapeFill(shape.Shape);
            return false;
        }

        var tile = new OfficeDrawing(tileWidth, tileHeight);
        tile.Fonts.AddRange(drawing.Fonts);
        pattern = chain.FirstOrDefault(server => server.HasElements) ?? pattern;
        SvgPaintContext tileStyle = ResolveDefinitionPaintContext(pattern, paintServers, ref unsupported);
        if ((contentViewport ?? references.PatternViewport) is { } box) tileStyle.DashPercentageReference = NormalizedSvgDiagonal(box.Width, box.Height);
        long chargedTiles = references.NestedPatternTiles;
        // Pattern x/y places the tile. Its content starts at the tile origin.
        AddSvgPatternTile(pattern, tile, tileStyle, paintServers, references, contentTransform,
            contentViewport ?? references.PatternViewport ?? ResolvePatternViewport(pattern, drawing, references),
            maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
            ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
        if (tile.Elements.Count == 0) {
            unsupported++;
            ClearShapeFill(shape.Shape);
            return false;
        }

        if (!TryCreateShapeClipPath(shape.Shape, out OfficeClipPath? clipPath)
            || !TryCreatePatternLayer(tile, drawing, clipPath!, shape.X, shape.Y, patternTransform, originX - viewX, originY - viewY,
                elementTransform, style.FillOpacity * style.Opacity, references, chargedTiles, out patternLayer)) {
            unsupported++;
            ClearShapeFill(shape.Shape);
            return false;
        }
        ClearShapeFill(shape.Shape);
        return true;
    }

    /// <summary>
    /// Repeats the tile inside the clip. The transform of the element moves the clip and the tiles, so the part of the
    /// shape that ends up inside the drawing is filled wherever the shape was before.
    /// </summary>
    private static bool TryCreatePatternLayer(
        OfficeDrawing tile,
        OfficeDrawing drawing,
        OfficeClipPath? clip,
        double clipX,
        double clipY,
        OfficeTransform patternTransform,
        double originX,
        double originY,
        OfficeTransform elementTransform,
        double opacity,
        SvgElementReferenceRegistry references,
        long chargedTiles,
        out OfficeDrawing? patternLayer) {
        patternLayer = null;
        try {
            if (!TryTransformSvgClip(ref clip, ref clipX, ref clipY, elementTransform)) return false;
            var repeated = new OfficeDrawing(drawing.Width, drawing.Height);
            AddPatternTiles(repeated, tile, ResolvePatternArea(drawing, clip!, clipX, clipY),
                patternTransform.Then(elementTransform), originX, originY, references, chargedTiles);
            var clipped = new OfficeDrawing(drawing.Width, drawing.Height);
            clipped.AddClippedDrawingForRendering(repeated, clipX, clipY, clip!, -clipX, -clipY);
            if (!references.TryChargePatternSurfaces(drawing.Width, drawing.Height, tile.Width, tile.Height)) return false;
            patternLayer = new OfficeDrawing(drawing.Width, drawing.Height);
            patternLayer.AddEffectDrawing(clipped, OfficeTransform.Identity, Math.Max(0D, Math.Min(1D, opacity)));
            return true;
        } catch (Exception exception) when (exception is ArgumentException or InvalidOperationException or OfficeLimitExceededException) {
            return false;
        }
    }

    /// <summary>Percentages in a pattern refer to the viewport around the pattern, not to a symbol that is painted with it.</summary>
    private static (double Width, double Height) ResolvePatternViewport(XElement pattern, OfficeDrawing drawing, SvgElementReferenceRegistry references) =>
        references.RootViewport is { } root && pattern.Ancestors().Count(ancestor => ancestor.Name.LocalName == "svg") == 1
            ? root : (drawing.Width, drawing.Height);

    /// <summary>Draws the content of a pattern. A pattern that needs itself has no paint inside its own tile.</summary>
    private static void AddSvgPatternTile(
        XElement pattern,
        OfficeDrawing tile,
        in SvgPaintContext tileStyle,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform contentTransform,
        (double Width, double Height) viewport,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        if (visited > maximumElements || !references.ActivePatterns.Add(pattern)) return;
        (double Width, double Height)? outerViewport = references.PatternViewport;
        try {
            // Percentages refer to the view box of the pattern or to the viewport around it, never to the tile.
            references.UseContentViewport(pattern, viewport);
            references.PatternViewport = viewport;
            AddChildren(pattern, tile, tileStyle, paintServers, references, contentTransform, 0D, 0D,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
        } finally {
            // Elements outside the pattern can show the same definitions, with percentages of another viewport.
            references.UseContentViewport(pattern, null);
            references.PatternViewport = outerViewport;
            references.ActivePatterns.Remove(pattern);
        }
    }

    private static void AddPatternTiles(OfficeDrawing repeated, OfficeDrawing tile, OfficeImagePlacement area,
        OfficeTransform transform, double originX, double originY, SvgElementReferenceRegistry references, long chargedTiles) {
        repeated.AddTilingPattern(tile, area, tile.Width, tile.Height,
            repeatX: true, repeatY: true, transform, originX, originY, MaximumSvgPatternTiles);
        // Every tile paints the patterns inside it again, so the tiles of nested patterns multiply.
        long nested = CountPatternTiles(tile);
        if (nested == 0L) return;
        int tiles = ((OfficeDrawingTilingPattern)repeated.Elements[repeated.Elements.Count - 1]).TileCount;
        if (!references.TryChargeNestedPatternTiles(chargedTiles, tiles, nested)) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "maxTileCount",
                SvgElementReferenceRegistry.MaximumNestedPatternTiles, message: "Nested SVG patterns exceed the tile-count limit.");
        }
    }

    /// <summary>The tiles painted by the patterns of a drawing, including those inside other tiles.</summary>
    private static long CountPatternTiles(OfficeDrawing drawing) {
        long count = 0L;
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingTilingPattern pattern) {
                count += pattern.TileCount * (1L + CountPatternTiles(pattern.InnerTile));
            } else if (element is OfficeDrawingGroup group) {
                count += CountPatternTiles(group.InnerDrawing);
            } else if (element is OfficeDrawingEffectGroup effect) {
                count += CountPatternTiles(effect.InnerDrawing);
                if (effect.SoftMask != null) count += CountPatternTiles(effect.SoftMask.InnerDrawing);
            }
        }
        return count;
    }

    /// <summary>
    /// The part of the drawing a pattern has to cover to fill the clip, so a small shape does not repeat its tile
    /// over the whole drawing. The margin keeps the edge of this area away from the edge of the shape.
    /// </summary>
    private static OfficeImagePlacement ResolvePatternArea(OfficeDrawing drawing, OfficeClipPath clip, double clipX, double clipY) {
        double marginX = drawing.Width / 100D, marginY = drawing.Height / 100D;
        double left = Math.Max(0D, clipX - marginX), top = Math.Max(0D, clipY - marginY);
        double right = Math.Min(drawing.Width, clipX + clip.Width + marginX), bottom = Math.Min(drawing.Height, clipY + clip.Height + marginY);
        return right > left && bottom > top
            ? new OfficeImagePlacement(left, top, ExtentWithin(left, right), ExtentWithin(top, bottom))
            : new OfficeImagePlacement(0D, 0D, drawing.Width, drawing.Height);
    }

    /// <summary>The distance between two edges, never rounded so far up that adding it to the start passes the end.</summary>
    private static double ExtentWithin(double start, double end) {
        double extent = end - start;
        return start + extent > end ? extent - end * 1e-15D : extent;
    }

    internal static bool TryCreateShapeClipPath(OfficeShape shape, out OfficeClipPath? clipPath) {
        clipPath = null;
        try {
            switch (shape.Kind) {
                case OfficeShapeKind.Rectangle:
                    clipPath = OfficeClipPath.Rectangle(shape.Width, shape.Height);
                    return true;
                case OfficeShapeKind.RoundedRectangle:
                    clipPath = OfficeClipPath.RoundedRectangle(shape.Width, shape.Height, shape.CornerRadius);
                    return true;
                case OfficeShapeKind.Ellipse:
                    clipPath = OfficeClipPath.Path(OfficeShapePresets.CreateEllipsePath(shape.Width / 2D, shape.Height / 2D,
                        shape.Width / 2D, shape.Height / 2D, clockwise: true));
                    return true;
                case OfficeShapeKind.Polygon:
                    if (shape.Points.Count < 3) return false;
                    var polygon = new List<OfficePathCommand>(shape.Points.Count + 1);
                    for (int index = 0; index < shape.Points.Count; index++) {
                        polygon.Add(index == 0
                            ? OfficePathCommand.MoveTo(shape.Points[index])
                            : OfficePathCommand.LineTo(shape.Points[index]));
                    }
                    polygon.Add(OfficePathCommand.Close());
                    clipPath = OfficeClipPath.Path(shape.Width, shape.Height, polygon, shape.FillRule);
                    return true;
                case OfficeShapeKind.Path:
                    // The outline can start away from the corner of the shape, so it keeps its place in the frame.
                    clipPath = OfficeClipPath.Path(shape.Width, shape.Height, shape.PathCommands, shape.FillRule);
                    return true;
                default:
                    return false;
            }
        } catch (ArgumentException) {
            return false;
        }
    }


    /// <summary>A view box sets the coordinates of the tile instead of patternContentUnits.</summary>
    private static bool HasSvgPatternViewBox(IReadOnlyList<XElement> chain, out IReadOnlyList<double> viewBox) {
        viewBox = Array.Empty<double>();
        return FindSvgAttribute(chain, "viewBox") is string text && TryParseNumberList(text, out viewBox) && viewBox.Count == 4;
    }

    private static bool TryResolveSvgPatternGeometry(
        SvgPaintServerRegistry paintServers,
        IReadOnlyList<XElement> chain,
        OfficeDrawingShape shape,
        SvgPaintAnchor? anchor,
        OfficeTransform elementTransform,
        double viewportWidth,
        double viewportHeight,
        double viewX,
        double viewY,
        out double x,
        out double y,
        out double width,
        out double height,
        out OfficeTransform transform,
        out OfficeTransform contentTransform,
        out (double Width, double Height)? contentViewport) {
        contentViewport = null;
        x = y = width = height = 0D;
        transform = contentTransform = OfficeTransform.Identity;
        // Browsers use the default for units they do not know.
        bool userSpace = "userSpaceOnUse".Equals(FindSvgAttribute(chain, "patternUnits")?.Trim(), StringComparison.OrdinalIgnoreCase);
        double boxX = shape.X, boxY = shape.Y, boxWidth = shape.Shape.Width, boxHeight = shape.Shape.Height, shownX = viewX, shownY = viewY;
        OfficeTransform toShape = OfficeTransform.Identity;
        if (anchor != null) {
            // Another element places the pattern. Its coordinates lead through the drawing to those of the shape.
            if (!elementTransform.TryInvert(out OfficeTransform inverse)) return false;
            toShape = anchor.Transform.Then(inverse);
            if (anchor.Box is { } box) (boxX, boxY, boxWidth, boxHeight) = (box.Left, box.Top, box.Right - box.Left, box.Bottom - box.Top);
            (viewX, viewY, viewportWidth, viewportHeight) = (anchor.ViewX, anchor.ViewY, anchor.ViewWidth, anchor.ViewHeight);
            contentViewport = (viewportWidth, viewportHeight);
        }
        bool objectBoundingBoxContent = "objectBoundingBox".Equals(FindSvgAttribute(chain, "patternContentUnits")?.Trim(), StringComparison.OrdinalIgnoreCase);

        if (userSpace) {
            if (!TryPatternUserLength(FindSvgAttribute(chain, "x"), viewportWidth, viewX, 0D, out x)
                || !TryPatternUserLength(FindSvgAttribute(chain, "y"), viewportHeight, viewY, 0D, out y)
                || !TryPatternUserLength(FindSvgAttribute(chain, "width"), viewportWidth, 0D, double.NaN, out width)
                || !TryPatternUserLength(FindSvgAttribute(chain, "height"), viewportHeight, 0D, double.NaN, out height)) return false;
        } else {
            if (!TryPatternBoxFraction(FindSvgAttribute(chain, "x"), 0D, out double xFraction)
                || !TryPatternBoxFraction(FindSvgAttribute(chain, "y"), 0D, out double yFraction)
                || !TryPatternBoxFraction(FindSvgAttribute(chain, "width"), double.NaN, out double widthFraction)
                || !TryPatternBoxFraction(FindSvgAttribute(chain, "height"), double.NaN, out double heightFraction)) return false;
            x = viewX + boxX + (xFraction * boxWidth);
            y = viewY + boxY + (yFraction * boxHeight);
            width = widthFraction * boxWidth;
            height = heightFraction * boxHeight;
        }
        if (width <= 0D || height <= 0D || width > viewportWidth * 4D || height > viewportHeight * 4D) return false;
        if (HasSvgPatternViewBox(chain, out IReadOnlyList<double> viewBox)) {
            if (viewBox[2] <= 0D || viewBox[3] <= 0D
                || !TryParsePreserveAspectRatio(FindSvgAttribute(chain, "preserveAspectRatio"), out SvgAspectAlignment alignment, out bool slice)) return false;
            contentViewport = (viewBox[2], viewBox[3]);
            contentTransform = OfficeTransform.Translate(-viewBox[0], -viewBox[1])
                .Then(ResolveViewportTransform(viewBox[2], viewBox[3], width, height, alignment, slice));
        } else if (objectBoundingBoxContent) {
            contentTransform = OfficeTransform.Scale(boxWidth, boxHeight);
        }
        // The transform refers to the origin of the coordinates, which is not the corner of the drawing when the view box starts elsewhere.
        transform = OfficeTransform.Translate(viewX, viewY).Then(paintServers.ResolveServerTransform(chain, "patternTransform"))
            .Then(OfficeTransform.Translate(-viewX, -viewY)).Then(toShape);
        x += shownX - viewX;
        y += shownY - viewY;
        return true;
    }

    private static bool TryPatternUserLength(string? text, double extent, double origin, double defaultValue, out double value) {
        value = defaultValue;
        if (string.IsNullOrWhiteSpace(text)) return !double.IsNaN(defaultValue);
        if (!TryViewportLength(text, extent, out value, out bool percentage)) return false;
        if (percentage) value += origin;
        return true;
    }

    private static bool TryPatternBoxFraction(string? text, double defaultValue, out double value) {
        value = defaultValue;
        if (string.IsNullOrWhiteSpace(text)) return !double.IsNaN(defaultValue);
        string normalized = text!.Trim();
        bool percentage = normalized.EndsWith("%", StringComparison.Ordinal);
        if (percentage) {
            if (HasSeparatedSvgNumericSuffix(normalized, 1)) return false;
            normalized = normalized.Substring(0, normalized.Length - 1);
        }
        if (!OfficeCssNumber.TryParse(normalized, out value)) return false;
        if (percentage) value /= 100D;
        return true;
    }

    private static void ClearShapeFill(OfficeShape shape) {
        shape.FillColor = null;
        shape.FillGradient = null;
        shape.FillRadialGradient = null;
        shape.FillOpacity = null;
    }
}
