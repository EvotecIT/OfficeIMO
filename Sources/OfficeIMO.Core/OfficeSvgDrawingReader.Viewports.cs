using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private static OfficeDrawing FitSvgViewport(OfficeDrawing scene, double width, double height,
        OfficeTransform transform, double maximumDimension, double maximumPixels, ref int unsupported) =>
        FitSvgViewport(scene, width, height, transform, maximumDimension, maximumPixels, ref unsupported, out _);

    private static OfficeDrawing FitSvgViewport(OfficeDrawing scene, double width, double height,
        OfficeTransform transform, double maximumDimension, double maximumPixels, ref int unsupported,
        out double additionalSurfacePixels) {
        additionalSurfacePixels = 0D;
        if (HasOverflowingLocalGeometry(scene) && transform.TryInvert(out OfficeTransform inverse)) {
            var visible = inverse.TransformRectangleBounds(0D, 0D, width, height);
            if (scene.TryExpandViewportCanvas(visible.Left, visible.Top, visible.Right, visible.Bottom,
                    maximumDimension, maximumPixels, out OfficeDrawing expanded, out double left, out double top)) {
                additionalSurfacePixels = expanded.MeasureRetainedViewportSurfacePixels()
                    - scene.MeasureRetainedViewportSurfacePixels();
                scene = expanded;
                transform = OfficeTransform.Translate(left, top).Then(transform);
            } else {
                unsupported++;
            }
        }
        return new OfficeDrawing(width, height).AddEffectDrawing(scene, transform);
    }

    // Positioned SVG text retains ink beyond its measured layout frame. The authored
    // viewport must therefore be explicit even when that frame appears to fit. Keep
    // the existing flat scene for ordinary primitives, including stroke metadata.
    private static bool HasNewlyRetainedSvgGeometry(OfficeDrawing drawing) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingText text && !text.ClipToFrame) return true;
            if (element is OfficeDrawingShape shape &&
                (shape.X < 0D || shape.Y < 0D || shape.X + shape.Shape.Width > drawing.Width ||
                 shape.Y + shape.Shape.Height > drawing.Height)) return true;
            if (element is OfficeDrawingEffectGroup effect && HasNewlyRetainedSvgGeometry(effect.InnerDrawing)) return true;
            if (element is OfficeDrawingGroup group && HasNewlyRetainedSvgGeometry(group.InnerDrawing)) return true;
        }
        return false;
    }

    // Viewport fitting must also account for transformed paint and stroke extent.
    private static bool HasOverflowingLocalGeometry(OfficeDrawing drawing) {
        return HasOverflowingLocalGeometry(drawing, OfficeTransform.Identity, drawing.Width, drawing.Height);
    }

    private static bool HasOverflowingLocalGeometry(OfficeDrawing drawing, OfficeTransform parent, double width, double height, bool includeShapes = true) {
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (includeShapes && element is OfficeDrawingShape shape) {
                double stroke = shape.Shape.StrokeColor.HasValue || shape.Shape.StrokeGradient != null || shape.Shape.StrokeRadialGradient != null
                    ? shape.Shape.StrokeWidth / 2D : 0D;
                if (shape.Shape.StrokeLineJoin == null || shape.Shape.StrokeLineJoin == OfficeStrokeLineJoin.Miter)
                    stroke *= Math.Max(1D, shape.Shape.StrokeMiterLimit);
                OfficeTransform transform = (shape.Shape.Transform ?? OfficeTransform.Identity)
                    .Then(OfficeTransform.Translate(shape.X, shape.Y)).Then(parent);
                var bounds = transform.TransformRectangleBounds(-stroke, -stroke,
                    shape.Shape.Width + stroke * 2D, shape.Shape.Height + stroke * 2D);
                if (bounds.Left < 0D || bounds.Top < 0D || bounds.Right > width || bounds.Bottom > height) return true;
            }
            if (includeShapes && element is OfficeDrawingImage image) {
                (double left, double top, double right, double bottom) = image.Projection.GetDestinationBounds();
                var bounds = parent.TransformRectangleBounds(left, top, right - left, bottom - top);
                if (bounds.Left < 0D || bounds.Top < 0D || bounds.Right > width || bounds.Bottom > height) return true;
            }
            if (element is OfficeDrawingText text) {
                var bounds = parent.TransformRectangleBounds(text.X, text.Y, text.Width, text.Height);
                if (bounds.Left < 0D || bounds.Top < 0D || bounds.Right > width || bounds.Bottom > height) return true;
            }
            if (element is OfficeDrawingEffectGroup effect) {
                OfficeTransform transform = effect.Transform.Then(parent);
                // A transformed text run's surface includes ink beyond its advance,
                // including italic bearings and synthetic bold. Clip that paint too.
                if (effect.HasCompleteLocalPaintBounds) {
                    var bounds = transform.TransformRectangleBounds(0D, 0D, effect.InnerDrawing.Width, effect.InnerDrawing.Height);
                    if (bounds.Left < 0D || bounds.Top < 0D || bounds.Right > width || bounds.Bottom > height) return true;
                }
                if (HasOverflowingLocalGeometry(effect.InnerDrawing, transform, width, height, includeShapes)) return true;
            }
            if (element is OfficeDrawingGroup group) {
                if (!includeShapes) {
                    OfficeTransform frame = group.FrameTransform?.CreateDestinationTransform() ?? OfficeTransform.Identity;
                    var clipBounds = frame.Then(parent).TransformRectangleBounds(group.X, group.Y, group.ClipPath.Width, group.ClipPath.Height);
                    if (clipBounds.Left < 0D || clipBounds.Top < 0D || clipBounds.Right > width || clipBounds.Bottom > height) return true;
                    continue;
                }
                OfficeTransform transform = OfficeTransform.Translate(group.X + group.ContentOffsetX, group.Y + group.ContentOffsetY);
                if (group.FrameTransform.HasValue) transform = transform.Then(group.FrameTransform.Value.CreateDestinationTransform());
                if (HasOverflowingLocalGeometry(group.InnerDrawing, transform.Then(parent), width, height, includeShapes)) return true;
            }
        }
        return false;
    }

    private static bool TryAddNestedSvgViewport(
        XElement element,
        OfficeDrawing drawing,
        SvgPaintContext style,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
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
        double x = ReadViewportCoordinate(element, "x", parentViewX, drawing.Width);
        double y = ReadViewportCoordinate(element, "y", parentViewY, drawing.Height);
        if (!TryNestedViewportLength(element.Attribute("width")?.Value, drawing.Width, out double width)
            || !TryNestedViewportLength(element.Attribute("height")?.Value, drawing.Height, out double height)
            || width <= 0D
            || height <= 0D
            || !IsSupportedSvgViewport(width, height, maximumViewportDimension, maximumViewportPixels)) {
            return false;
        }

        double childViewX = 0D;
        double childViewY = 0D;
        double childViewWidth = width;
        double childViewHeight = height;
        string? viewBoxText = element.Attribute("viewBox")?.Value;
        if (!string.IsNullOrWhiteSpace(viewBoxText)) {
            if (!TryParseNumberList(viewBoxText, out IReadOnlyList<double> viewBox)
                || viewBox.Count != 4
                || viewBox[2] <= 0D
                || viewBox[3] <= 0D
                || !IsSupportedSvgViewport(viewBox[2], viewBox[3], maximumViewportDimension, maximumViewportPixels)) {
                return false;
            }
            childViewX = viewBox[0];
            childViewY = viewBox[1];
            childViewWidth = viewBox[2];
            childViewHeight = viewBox[3];
        }
        if (!TryParsePreserveAspectRatio(element.Attribute("preserveAspectRatio")?.Value,
                out SvgAspectAlignment alignment, out bool slice)) return false;
        var viewportBudget = references.CaptureSurfaceBudget();
        if (!references.TryChargeNestedViewport(width, height, childViewWidth, childViewHeight)) return false;

        double viewportOpacity = style.Opacity;
        style.Opacity = 1D;
        bool hasEffects = TryResolveSvgEffects(
            element,
            width,
            height,
            drawing.Fonts,
            style,
            paintServers,
            references,
            transform,
            parentViewX,
            parentViewY,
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
        if (objectMask) unsupported++;
        if (softMask != null && !references.TryChargeIntermediateSurface(width, height, 3)) {
            references.RestoreSurfaceBudget(viewportBudget);
            return false;
        }

        var scene = new OfficeDrawing(childViewWidth, childViewHeight);
        scene.Fonts.AddRange(drawing.Fonts);
        // The caller already resolved the viewport element's own transform into the incoming
        // viewport transform. Its local child coordinate system therefore always starts at identity.
        OfficeTransform childTransform = OfficeTransform.Identity;
        OfficeTransform viewportTransform = ResolveViewportTransform(
            childViewWidth, childViewHeight, width, height, alignment, slice);
        style.EnterDrawing(viewportTransform.Then(OfficeTransform.Translate(x, y)).Then(transform));
        long chargedTiles = references.NestedPatternTiles;
        style.DashPercentageReference = NormalizedSvgDiagonal(childViewWidth, childViewHeight);
        AddChildren(
            element, scene, style, paintServers, references, childTransform, childViewX, childViewY,
            maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
            ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);

        string? clipValue = ReadPresentationProperty(element, "clip-path");
        if (!string.IsNullOrWhiteSpace(clipValue) && !clipValue!.Trim().Equals("none", StringComparison.OrdinalIgnoreCase)) {
            if (TryApplySvgClip(scene, clipValue!, references, paintServers, childTransform, childViewX, childViewY,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, depth, ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported,
                    out OfficeDrawing? clippedScene)) scene = clippedScene!;
            else unsupported++;
        }

        if (!hasEffects && viewportOpacity >= 1D && IsSvgOverflowVisible(element)) {
            AddOverflowingSvgScene(drawing, scene, viewportTransform.Then(OfficeTransform.Translate(x, y)).Then(transform),
                references, maximumViewportDimension, maximumViewportPixels, ref unsupported);
            return true;
        }
        OfficeDrawing viewport = FitSvgViewport(scene, width, height, viewportTransform,
            maximumViewportDimension, maximumViewportPixels, ref unsupported, out double additionalSurfacePixels);
        if (!references.TryChargeNestedViewportExpansion(additionalSurfacePixels)) {
            references.RestoreSurfaceBudget(viewportBudget);
            unsupported++;
            return false;
        }
        viewport.Fonts.AddRange(drawing.Fonts);
        var clipped = new OfficeDrawing(width, height);
        clipped.Fonts.AddRange(drawing.Fonts);
        clipped.AddClippedDrawing(viewport, 0D, 0D, OfficeClipPath.Rectangle(width, height));
        OfficeDrawing content = clipped;
        if (hasEffects) {
            TryApplySvgFilter(content, filterEffect, references, references.NestedPatternTiles - chargedTiles, OfficeTransform.Identity, maximumElements,
                ref visited, ref unsupported, out content);
        }
        drawing.AddEffectDrawing(
            content,
            OfficeTransform.Translate(x, y).Then(transform),
            blendMode,
            softMask, viewportOpacity);
        return true;
    }

    private static bool TryNestedViewportLength(string? text, double reference, out double value) {
        if (string.IsNullOrWhiteSpace(text)) {
            value = reference;
            return true;
        }
        return TryViewportLength(text, reference, out value, out _);
    }
}
