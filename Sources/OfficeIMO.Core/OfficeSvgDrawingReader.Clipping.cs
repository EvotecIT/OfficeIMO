using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static bool TryApplySvgClip(
        OfficeDrawing content, string reference, SvgElementReferenceRegistry references,
        SvgPaintServerRegistry paintServers, OfficeTransform elementTransform,
        double viewX, double viewY, int maximumElements, double maximumViewportDimension, double maximumViewportPixels, int depth, ref int visited,
        ref int pathCommands, ref bool pathCommandLimitExceeded, ref int unsupported,
        out OfficeDrawing? clipped) {
        clipped = null;
        if (!references.TryEnterLocal(reference, out string id, out XElement? definition)) return false;
        try {
            if (definition == null || !definition.Name.LocalName.Equals("clipPath", StringComparison.Ordinal)) return false;
            string? nestedClip = ReadPresentationProperty(definition, "clip-path");
            bool simple = string.IsNullOrWhiteSpace(nestedClip) || nestedClip!.Trim().Equals("none", StringComparison.OrdinalIgnoreCase);
            double width = content.Width, height = content.Height;
            OfficeTransform transform = ResolveTransform(definition, elementTransform, viewX, viewY, ref unsupported);
            if ("objectBoundingBox".Equals(definition.Attribute("clipPathUnits")?.Value.Trim(), StringComparison.OrdinalIgnoreCase)) {
                if (!elementTransform.TryInvert(out OfficeTransform inverse)
                    || !TryGetSvgFilterGeometryBounds(content.Elements, out SvgInteractiveBounds bounds, inverse)
                    || bounds.Right <= bounds.Left || bounds.Bottom <= bounds.Top) {
                    clipped = new OfficeDrawing(content.Width, content.Height);
                    return true;
                }
                // The transform of the clip path applies outside the box of the element.
                transform = OfficeTransform.Scale(bounds.Right - bounds.Left, bounds.Bottom - bounds.Top)
                    .Then(OfficeTransform.Translate(bounds.Left, bounds.Top)).Then(transform);
                definition = references.GetObjectUnitContent(definition);
                viewX = viewY = 0D;
                width = height = 1D;
            }
            XElement[] children = definition.Elements().Where(child =>
                IsNativeSvgElement(child, references.NativeNamespace) &&
                child.Name.LocalName is not "title" and not "desc" and not "metadata").Take(2).ToArray();
            if (children.Length == 0) {
                clipped = new OfficeDrawing(content.Width, content.Height);
                return true;
            }
            XElement child = children[0];
            string? childClip = ReadPresentationProperty(child, "clip-path");
            simple &= children.Length == 1 && child.Name.LocalName is "rect" or "circle" or "ellipse" or "polygon" or "path" or "line"
                && (string.IsNullOrWhiteSpace(childClip) || childClip!.Trim().Equals("none", StringComparison.OrdinalIgnoreCase));
            if (!simple) {
                clipped = ClipToSvgContent(content, definition, nestedClip, references, paintServers, transform, viewX, viewY,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                    ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
                return clipped != null;
            }
            if (++visited > maximumElements) return false;
            SvgPaintContext style = ResolveDefinitionPaintContext(child, paintServers, ref unsupported);
            if (!style.Visible || IsEmptySvgClipGeometry(child, width, height)) {
                clipped = new OfficeDrawing(content.Width, content.Height);
                return true;
            }
            OfficeDrawingShape? shape = child.Name.LocalName switch {
                "rect" => CreateRectangle(child, style, viewX, viewY, width, height, ref unsupported),
                "circle" => CreateCircle(child, style, viewX, viewY, width, height),
                "ellipse" => CreateEllipse(child, style, viewX, viewY, width, height),
                "polygon" => CreatePolygon(child, style, viewX, viewY, true, ref pathCommands, ref pathCommandLimitExceeded, references.MaxGeometryCommands),
                "path" => CreatePath(child, style, viewX, viewY, ref pathCommands, ref pathCommandLimitExceeded, references.MaxGeometryCommands),
                _ => null
            };
            if (shape == null) {
                if (child.Name.LocalName.Equals("path", StringComparison.Ordinal) &&
                    OfficeSvgPathDataParser.TryParse(child.Attribute("d")?.Value, MaximumSvgPathCommands,
                        out var commands, out _, allowEmptyGeometry: true) && commands.All(command => command.Kind is OfficePathCommandKind.MoveTo or OfficePathCommandKind.Close)) {
                    clipped = new OfficeDrawing(content.Width, content.Height);
                    return true;
                }
                return false;
            }
            shape.Shape.FillRule = ResolveSvgClipRule(child, OfficeFillRule.NonZero);
            transform = ResolveTransform(child, transform, viewX, viewY, ref unsupported);
            if (!transform.TryInvert(out _)) {
                clipped = new OfficeDrawing(content.Width, content.Height);
                return true;
            }
            if (!TryCreateDestinationSvgClip(shape, transform, out OfficeClipPath? path, out double x, out double y)) return false;
            clipped = new OfficeDrawing(content.Width, content.Height)
                .AddClippedDrawingForRendering(content, x, y, path!, -x, -y);
            return true;
        } catch (ArgumentException) {
            return false;
        } finally {
            references.Exit(id);
        }
    }

    private static OfficeFillRule ResolveSvgClipRule(XElement element, OfficeFillRule inherited) {
        foreach (XElement ancestor in element.AncestorsAndSelf()) {
            string? rule = ReadPresentationProperty(ancestor, "clip-rule")?.Trim();
            if (rule == null) continue;
            if (rule.Equals("evenodd", StringComparison.OrdinalIgnoreCase)) return OfficeFillRule.EvenOdd;
            if (rule.Equals("nonzero", StringComparison.OrdinalIgnoreCase)) return OfficeFillRule.NonZero;
        }
        return inherited;
    }

    /// <summary>
    /// Clips to the union of several shapes, text and referenced shapes, each with its own clip. The clip is painted
    /// as an opaque silhouette, so it works as an alpha mask.
    /// </summary>
    private static OfficeDrawing? ClipToSvgContent(
        OfficeDrawing content, XElement definition, string? nestedClip, SvgElementReferenceRegistry references,
        SvgPaintServerRegistry paintServers, OfficeTransform transform, double viewX, double viewY,
        int maximumElements, double maximumViewportDimension, double maximumViewportPixels, int depth,
        ref int visited, ref int pathCommands, ref bool pathCommandLimitExceeded, ref int unsupported) {
        if (depth >= MaximumSvgNestingDepth || !references.TryChargeEffectSurfaces(content.Width, content.Height, hasSoftMask: true)) return null;
        var silhouette = new OfficeDrawing(content.Width, content.Height);
        silhouette.Fonts.AddRange(content.Fonts);
        SvgPaintContext style = ResolveDefinitionPaintContext(definition, paintServers, ref unsupported);
        style.ClipContent = true;
        style.Displayed = true;
        style.FillRule = ResolveSvgClipRule(definition, OfficeFillRule.NonZero);
        foreach (XElement child in definition.Elements()) {
            references.CancellationToken.ThrowIfCancellationRequested();
            if (visited > maximumElements) return null;
            if (!IsSvgClipShape(child, references, allowUse: true)) {
                visited++;
                continue;
            }
            AddElement(child, silhouette, style, paintServers, references, transform, viewX, viewY,
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
        }
        if (nestedClip != null && !nestedClip.Trim().Equals("none", StringComparison.OrdinalIgnoreCase)) {
            if (TryApplySvgClip(silhouette, nestedClip, references, paintServers, transform, viewX, viewY,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                    ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported, out OfficeDrawing? nested)) silhouette = nested!;
            else unsupported++;
        }
        var clipped = new OfficeDrawing(content.Width, content.Height);
        if (silhouette.Elements.Count > 0) {
            clipped.AddEffectDrawing(content, OfficeTransform.Identity, OfficeBlendMode.Normal, new OfficeDrawingSoftMask(silhouette, OfficeSoftMaskMode.Alpha));
        }
        return clipped;
    }

    /// <summary>A clip path holds shapes, text and direct references to them. Groups and other elements do not count.</summary>
    private static bool IsSvgClipShape(XElement element, SvgElementReferenceRegistry references, bool allowUse) {
        if (!IsNativeSvgElement(element, references.NativeNamespace)) return false;
        string name = element.Name.LocalName;
        if (name is "rect" or "circle" or "ellipse" or "polygon" or "polyline" or "path" or "text") return true;
        if (name != "use" || !allowUse || !references.TryEnter(element, out string id, out XElement? target)) return false;
        references.Exit(id);
        return IsSvgClipShape(target!, references, allowUse: false);
    }
}
