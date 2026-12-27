using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int MaximumRenderedSvgMarkers = 4096;

    private static bool TryAddSvgMarkers(
        XElement element,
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
        out OfficeDrawing? markerLayer) {
        markerLayer = null;
        if (style.MarkerStart == null && style.MarkerMid == null && style.MarkerEnd == null) return false;
        // Only these shapes have markers; a rectangle or circle that inherits the property has none.
        string shapeName = element.Name.LocalName;
        if (shapeName is not ("path" or "line" or "polyline" or "polygon")) return false;
        IReadOnlyList<SvgMarkerPlacement> placements = ResolveSvgMarkerPlacements(element, shapeName, shape, viewX, viewY);
        if (placements.Count == 0) {
            unsupported++;
            return false;
        }
        if (placements.Count > MaximumRenderedSvgMarkers) {
            unsupported++;
            return false;
        }

        var layer = new OfficeDrawing(drawing.Width, drawing.Height);
        layer.Fonts.AddRange(drawing.Fonts);
        var layerBudget = references.CaptureSurfaceBudget();
        bool rendered = false;
        SvgPaintContext shown = style;
        if (references.UsesContextPaint(element)) {
            SetContextPaint(ref shown, style, new SvgPaintAnchor {
                Box = new SvgInteractiveBounds(shape.X, shape.Y, shape.X + shape.Shape.Width, shape.Y + shape.Shape.Height),
                ViewX = viewX, ViewY = viewY, ViewWidth = drawing.Width, ViewHeight = drawing.Height, Transform = elementTransform
            }, paintServers);
        }
        foreach (SvgMarkerPlacement placement in placements) {
            string? reference = placement.Kind switch {
                SvgMarkerPlacementKind.Start => style.MarkerStart,
                SvgMarkerPlacementKind.Mid => style.MarkerMid,
                _ => style.MarkerEnd
            };
            if (reference == null) continue;
            var placementBudget = references.CaptureSurfaceBudget();
            if (!TryRenderSvgMarker(reference, placement, elementTransform, layer, shown, paintServers, references,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                    ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported)) {
                references.RestoreSurfaceBudget(placementBudget);
                continue;
            }
            rendered = true;
        }
        if (!rendered) {
            references.RestoreSurfaceBudget(layerBudget);
            return false;
        }
        if (!references.TryChargeIntermediateSurface(drawing.Width, drawing.Height)) {
            references.RestoreSurfaceBudget(layerBudget);
            unsupported++;
            return false;
        }
        markerLayer = layer;
        return true;
    }

    private static bool TryRenderSvgMarker(
        string reference,
        SvgMarkerPlacement placement,
        OfficeTransform elementTransform,
        OfficeDrawing layer,
        in SvgPaintContext inheritedStyle,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded,
        ref int unsupported) {
        SvgElementReferenceEntryResult entry = references.TryEnterLocalDetailed(reference, "marker", out string id, out XElement? marker);
        if (entry != SvgElementReferenceEntryResult.Entered) {
            if (!references.IsMissingLocal(reference, "marker")) unsupported++;
            return false;
        }
        try {
            if (!TrySvgLength(marker!.Attribute("markerWidth")?.Value ?? "3", out double markerWidth)
                || !TrySvgLength(marker.Attribute("markerHeight")?.Value ?? "3", out double markerHeight)
                || markerWidth <= 0D
                || markerHeight <= 0D) {
                unsupported++;
                return false;
            }
            // A marker without an explicit viewBox uses its authored marker viewport as
            // the user-space coordinate system. markerUnits scales the viewport at the
            // placement site; it must not also enlarge that coordinate system or the two
            // changes cancel out in ResolveViewportTransform.
            double markerUserWidth = markerWidth;
            double markerUserHeight = markerHeight;
            string markerUnits = marker.Attribute("markerUnits")?.Value.Trim() ?? "strokeWidth";
            if (!markerUnits.Equals("userSpaceOnUse", StringComparison.OrdinalIgnoreCase)) {
                markerWidth *= Math.Max(0.01D, inheritedStyle.StrokeWidth);
                markerHeight *= Math.Max(0.01D, inheritedStyle.StrokeWidth);
            }
            if (!IsSupportedSvgViewport(markerWidth, markerHeight, maximumViewportDimension, maximumViewportPixels)) {
                unsupported++;
                return false;
            }

            IReadOnlyList<double> viewBox;
            if (marker.Attribute("viewBox") == null) {
                viewBox = new[] { 0D, 0D, markerUserWidth, markerUserHeight };
            } else if (!TryParseNumberList(marker.Attribute("viewBox")?.Value, out viewBox)
                       || viewBox.Count != 4
                       || viewBox[2] <= 0D
                       || viewBox[3] <= 0D) {
                unsupported++;
                return false;
            }
            if (!IsSupportedSvgViewport(viewBox[2], viewBox[3], maximumViewportDimension, maximumViewportPixels)) {
                unsupported++;
                return false;
            }
            if (!TryParsePreserveAspectRatio(marker.Attribute("preserveAspectRatio")?.Value, out SvgAspectAlignment alignment, out bool slice)
                || !TryMarkerCoordinate(marker.Attribute("refX")?.Value, viewBox[2], 0D, out double refX)
                || !TryMarkerCoordinate(marker.Attribute("refY")?.Value, viewBox[3], 0D, out double refY)
                || !TryResolveMarkerAngle(marker.Attribute("orient")?.Value, placement, out double angle)) {
                unsupported++;
                return false;
            }

            var scene = new OfficeDrawing(viewBox[2], viewBox[3]);
            scene.Fonts.AddRange(layer.Fonts);
            // Marker content inherits from the marker's own ancestors, not from the shape that shows it.
            SvgPaintContext markerStyle = ResolveDefinitionPaintContext(marker, paintServers, ref unsupported);
            OfficeTransform viewportTransform = ResolveViewportTransform(viewBox[2], viewBox[3], markerWidth, markerHeight, alignment, slice);
            OfficePoint refPoint = viewportTransform.TransformPoint(new OfficePoint(refX - viewBox[0], refY - viewBox[1]));
            OfficeTransform placementTransform = viewportTransform
                .Then(OfficeTransform.Translate(-refPoint.X, -refPoint.Y))
                .Then(OfficeTransform.RotateDegrees(angle))
                .Then(OfficeTransform.Translate(placement.Point.X, placement.Point.Y))
                .Then(elementTransform);
            markerStyle.ContextFill = inheritedStyle.ContextFill;
            markerStyle.ContextStroke = inheritedStyle.ContextStroke;
            markerStyle.EnterDrawing(placementTransform);
            markerStyle.Displayed = true;
            markerStyle.DashPercentageReference = NormalizedSvgDiagonal(viewBox[2], viewBox[3]);
            double markerOpacity = markerStyle.Opacity;
            if (markerOpacity <= 0D) return false;
            markerStyle.Opacity = inheritedStyle.Opacity;
            markerStyle.MarkerStart = null;
            markerStyle.MarkerMid = null;
            markerStyle.MarkerEnd = null;
            OfficeTransform markerContentTransform = ResolveTransform(marker, OfficeTransform.Identity, viewBox[0], viewBox[1], ref unsupported);
            AddChildren(marker, scene, markerStyle, paintServers, references, markerContentTransform, viewBox[0], viewBox[1],
                maximumElements, maximumViewportDimension, maximumViewportPixels, depth + 1,
                ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref unsupported);
            if (scene.Elements.Count == 0) return false;
            if (!references.TryChargeMarkerScene(viewBox[2], viewBox[3])) {
                unsupported++;
                return false;
            }

            if (viewportTransform.TryInvert(out OfficeTransform inverseViewport)) {
                // The marker viewport clips its content. It can be larger than the viewBox, or smaller with "slice".
                var clip = inverseViewport.TransformRectangleBounds(0D, 0D, markerWidth, markerHeight);
                bool visible = IsSvgOverflowVisible(marker), overflows = HasOverflowingLocalGeometry(scene);
                bool smaller = clip.Left > 0.000001D || clip.Top > 0.000001D || clip.Right < viewBox[2] - 0.000001D || clip.Bottom < viewBox[3] - 0.000001D;
                if (visible) {
                    clip = (Math.Min(clip.Left, -viewBox[2] * 4D), Math.Min(clip.Top, -viewBox[3] * 4D),
                        Math.Max(clip.Right, viewBox[2] * 5D), Math.Max(clip.Bottom, viewBox[3] * 5D));
                }
                double offsetX = 0D, offsetY = 0D;
                if (overflows) {
                    double before = scene.MeasureRetainedViewportSurfacePixels();
                    if (scene.TryExpandViewportCanvas(Math.Min(0D, clip.Left), Math.Min(0D, clip.Top), Math.Max(viewBox[2], clip.Right), Math.Max(viewBox[3], clip.Bottom),
                            maximumViewportDimension, maximumViewportPixels, out OfficeDrawing expanded, out double expandedX, out double expandedY)
                        && references.TryChargeIntermediateSurfaceExpansion(expanded.MeasureRetainedViewportSurfacePixels() - before)) {
                        scene = expanded;
                        (offsetX, offsetY) = (expandedX, expandedY);
                        placementTransform = OfficeTransform.Translate(offsetX, offsetY).Then(placementTransform);
                    } else {
                        unsupported++;
                    }
                }
                if (!visible && (overflows || smaller)) {
                    double left = Math.Max(0D, clip.Left - offsetX), top = Math.Max(0D, clip.Top - offsetY);
                    double right = Math.Min(scene.Width, clip.Right - offsetX), bottom = Math.Min(scene.Height, clip.Bottom - offsetY);
                    if (right <= left || bottom <= top) return false;
                    var clipped = new OfficeDrawing(scene.Width, scene.Height);
                    clipped.AddClippedDrawing(scene, left, top, OfficeClipPath.Rectangle(right - left, bottom - top), -left, -top);
                    scene = clipped;
                }
            }
            layer.AddEffectDrawing(scene, placementTransform, OfficeBlendMode.Normal, null, markerOpacity);
            return true;
        } finally {
            references.Exit(id);
        }
    }

    private static bool TryMarkerCoordinate(string? text, double extent, double fallback, out double value) {
        value = fallback;
        return string.IsNullOrWhiteSpace(text) || TryViewportLength(text, extent, out value, out _);
    }

    private static bool TryResolveMarkerAngle(string? orient, SvgMarkerPlacement placement, out double angle) {
        angle = placement.AngleDegrees;
        if (string.IsNullOrWhiteSpace(orient) || orient!.Trim().Equals("0", StringComparison.OrdinalIgnoreCase)) {
            angle = 0D;
            return true;
        }
        string normalized = orient.Trim();
        if (normalized.Equals("auto", StringComparison.OrdinalIgnoreCase)) return true;
        if (normalized.Equals("auto-start-reverse", StringComparison.OrdinalIgnoreCase)) {
            if (placement.Kind == SvgMarkerPlacementKind.Start) angle += 180D;
            return true;
        }
        if (char.IsLetter(normalized[normalized.Length - 1])) return TryFilterAngle(normalized, out angle);
        return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out angle)
            && !double.IsNaN(angle)
            && !double.IsInfinity(angle);
    }

    /// <summary>Places the start and end markers at the ends of the whole path and the others at every vertex between them.</summary>
    private static IReadOnlyList<SvgMarkerPlacement> ResolveSvgMarkerPlacements(XElement element, string name, OfficeDrawingShape shape, double viewX, double viewY) {
        IReadOnlyList<OfficePathCommand> commands;
        double offsetX = shape.X, offsetY = shape.Y;
        var arcJoints = new HashSet<int>();
        if (name == "path") {
            // The shape was already read with the document's command limit.
            _ = OfficeSvgPathDataParser.TryParse(element.Attribute("d")?.Value, int.MaxValue, out commands, out _, arcJoints: arcJoints);
            offsetX = -viewX;
            offsetY = -viewY;
        } else if (shape.Shape.Kind == OfficeShapeKind.Path) {
            commands = shape.Shape.PathCommands;
        } else {
            var lines = new List<OfficePathCommand>();
            foreach (OfficePoint point in shape.Shape.Points) lines.Add(lines.Count == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point));
            if (name == "polygon") lines.Add(OfficePathCommand.Close());
            commands = lines;
        }

        var vertices = new List<(OfficePoint Point, double? Incoming, double? Outgoing)>();
        int subpath = 0;
        OfficePoint current = default;
        for (int index = 0; index < commands.Count; index++) {
            OfficePathCommand command = commands[index];
            if (command.Kind == OfficePathCommandKind.MoveTo) {
                current = command.Point;
                subpath = vertices.Count;
                vertices.Add((current, null, null));
                continue;
            }
            if (vertices.Count == 0) continue;
            OfficePoint end = command.Kind == OfficePathCommandKind.Close ? vertices[subpath].Point : command.Point;
            OfficePoint first = command.Kind is OfficePathCommandKind.CubicBezierTo or OfficePathCommandKind.QuadraticBezierTo ? command.ControlPoint1 : end;
            OfficePoint second = command.Kind == OfficePathCommandKind.CubicBezierTo ? command.ControlPoint2 : first;
            double? leaving = SegmentAngle(current, first) ?? SegmentAngle(current, second) ?? SegmentAngle(current, end);
            double? arriving = command.Kind is OfficePathCommandKind.CubicBezierTo or OfficePathCommandKind.QuadraticBezierTo
                ? SegmentAngle(second, end) ?? SegmentAngle(first, end) ?? SegmentAngle(current, end) : leaving;
            var previous = vertices[vertices.Count - 1];
            if (!arcJoints.Contains(index - 1)) vertices[vertices.Count - 1] = (previous.Point, previous.Incoming, leaving ?? previous.Incoming);
            current = end;
            if (arcJoints.Contains(index)) continue;
            if (command.Kind == OfficePathCommandKind.Close) {
                // The closing line meets the first segment of the subpath at both of its vertices.
                var opening = vertices[subpath];
                double? closing = arriving ?? vertices[vertices.Count - 1].Incoming;
                vertices[subpath] = (opening.Point, closing, opening.Outgoing);
                vertices.Add((end, closing, opening.Outgoing));
            } else {
                vertices.Add((end, arriving ?? previous.Outgoing ?? previous.Incoming, null));
            }
        }

        var result = new List<SvgMarkerPlacement>(vertices.Count + 1);
        for (int index = 0; index < vertices.Count && vertices.Count > 1; index++) {
            var (point, incoming, outgoing) = vertices[index];
            double angle = incoming ?? outgoing ?? 0D;
            if (incoming.HasValue && outgoing.HasValue) angle += Math.IEEERemainder(outgoing.Value - incoming.Value, 360D) / 2D;
            var placed = new OfficePoint(point.X + offsetX, point.Y + offsetY);
            result.Add(new SvgMarkerPlacement(placed, angle, index == 0 ? SvgMarkerPlacementKind.Start
                : index == vertices.Count - 1 ? SvgMarkerPlacementKind.End : SvgMarkerPlacementKind.Mid));
        }
        return result;
    }

    private static double? SegmentAngle(OfficePoint start, OfficePoint end) =>
        start.X == end.X && start.Y == end.Y ? null : Math.Atan2(end.Y - start.Y, end.X - start.X) * 180D / Math.PI;

    private enum SvgMarkerPlacementKind {
        Start,
        Mid,
        End
    }

    private readonly struct SvgMarkerPlacement {
        internal SvgMarkerPlacement(OfficePoint point, double angleDegrees, SvgMarkerPlacementKind kind) {
            Point = point;
            AngleDegrees = angleDegrees;
            Kind = kind;
        }

        internal OfficePoint Point { get; }
        internal double AngleDegrees { get; }
        internal SvgMarkerPlacementKind Kind { get; }
    }
}
