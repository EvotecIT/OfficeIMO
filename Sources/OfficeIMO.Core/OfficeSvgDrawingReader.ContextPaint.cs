using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    /// <summary>
    /// The element whose paint server fills other content through context-fill or context-stroke. Its box and coordinates
    /// place the gradient or pattern, not those of the content.
    /// </summary>
    private sealed class SvgPaintAnchor {
        /// <summary>The box in the drawing, before the transform of the element. Null without geometry.</summary>
        internal SvgInteractiveBounds? Box;
        internal double ViewX, ViewY, ViewWidth, ViewHeight;
        /// <summary>From the coordinates of the element to the drawing that shows the content.</summary>
        internal OfficeTransform Transform;

        // A shape without a width or a height is drawn with a tiny one.
        internal bool HasBox => Box is { } box && box.Right - box.Left > 0.00011D && box.Bottom - box.Top > 0.00011D;

        internal SvgPaintAnchor Move(OfficeTransform transform) {
            var moved = (SvgPaintAnchor)MemberwiseClone();
            moved.Transform = Transform.Then(transform);
            return moved;
        }
    }

    /// <summary>Hands the paint of a use element to the content it shows.</summary>
    private static void SetUseContextPaint(
        XElement use,
        XElement target,
        OfficeDrawing drawing,
        ref SvgPaintContext style,
        SvgPaintServerRegistry paintServers,
        SvgElementReferenceRegistry references,
        OfficeTransform transform,
        OfficeTransform placement,
        double viewX,
        double viewY,
        int maximumElements,
        double maximumViewportDimension,
        double maximumViewportPixels,
        int depth,
        ref int visited,
        ref int pathCommands,
        ref bool pathCommandLimitExceeded) {
        if (style.ClipContent || !references.UsesContextPaint) return;
        var anchor = new SvgPaintAnchor { ViewX = viewX, ViewY = viewY, ViewWidth = drawing.Width, ViewHeight = drawing.Height, Transform = placement };
        if ((style.FillPaint.NeedsBox(paintServers) || style.StrokePaint.NeedsBox(paintServers)) && placement.TryInvert(out OfficeTransform inverse)) {
            // The box is that of the shown content, so its geometry is drawn once more without paint and effects.
            var geometry = new OfficeDrawing(drawing.Width, drawing.Height);
            geometry.Fonts.AddRange(drawing.Fonts);
            SvgPaintContext plain = style;
            plain.ClipContent = true;
            int ignored = 0;
            if (target.Name.LocalName == "symbol") {
                AddReferencedSymbol(use, target, geometry, plain, paintServers, references, transform, viewX, viewY,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                    ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref ignored);
            } else {
                AddElement(target, geometry, plain, paintServers, references, placement, viewX, viewY,
                    maximumElements, maximumViewportDimension, maximumViewportPixels, depth,
                    ref visited, ref pathCommands, ref pathCommandLimitExceeded, ref ignored);
            }
            if (TryGetSvgFilterGeometryBounds(geometry.Elements, out SvgInteractiveBounds box, inverse)) anchor.Box = box;
        }
        SetContextPaint(ref style, style, anchor, paintServers);
    }

    /// <summary>Sets the paint that context-fill and context-stroke refer to.</summary>
    private static void SetContextPaint(ref SvgPaintContext style, in SvgPaintContext source, SvgPaintAnchor anchor, SvgPaintServerRegistry paintServers) {
        style.ContextFill = source.FillPaint.Anchor(anchor, source.FillFallback, paintServers);
        style.ContextStroke = source.StrokePaint.Anchor(anchor, source.StrokeFallback, paintServers);
    }

    private readonly partial struct SvgResolvedPaint {
        internal SvgResolvedPaint(OfficeColor? color, OfficeLinearGradient? linear, OfficeRadialGradient? radial, SvgGradientDefinition? deferred,
            XElement? pattern, SvgPaintAnchor? patternAnchor) {
            Color = color;
            LinearGradient = linear;
            RadialGradient = radial;
            DeferredGradient = deferred;
            Pattern = pattern;
            PatternAnchor = patternAnchor;
        }

        private bool IsAnchored => PatternAnchor != null || DeferredGradient is { Anchored: true };

        /// <summary>Whether the paint depends on the box of the element.</summary>
        internal bool NeedsBox(SvgPaintServerRegistry paintServers) {
            if (IsAnchored) return false;
            if (Pattern == null) return LinearGradient != null || RadialGradient != null || DeferredGradient is { UserSpaceOnUse: false };
            IReadOnlyList<XElement> chain = paintServers.GetReferenceChain(Pattern);
            return FindSvgAttribute(chain, "patternUnits")?.Trim() != "userSpaceOnUse"
                || (FindSvgAttribute(chain, "patternContentUnits")?.Trim() == "objectBoundingBox" && !HasSvgPatternViewBox(chain, out _));
        }

        /// <summary>Ties a gradient or pattern to an element. Paint that already belongs to an outer element keeps it.</summary>
        internal SvgResolvedPaint Anchor(SvgPaintAnchor anchor, OfficeColor? fallback, SvgPaintServerRegistry paintServers) {
            if (IsAnchored || Color.HasValue) return this;
            if (NeedsBox(paintServers) && !anchor.HasBox) return fallback.HasValue ? new SvgResolvedPaint(fallback.Value) : default;
            if (Pattern != null) return new SvgResolvedPaint(null, null, null, null, Pattern, anchor);
            SvgGradientDefinition? definition = DeferredGradient
                ?? (LinearGradient != null ? SvgGradientDefinition.FromBox(LinearGradient) : RadialGradient != null ? SvgGradientDefinition.FromBox(RadialGradient) : null);
            return definition == null ? this : new SvgResolvedPaint(definition.Anchor(anchor));
        }

        /// <summary>Follows the content into a drawing with other coordinates.</summary>
        internal SvgResolvedPaint Move(OfficeTransform transform) =>
            PatternAnchor != null ? new SvgResolvedPaint(null, null, null, null, Pattern, PatternAnchor.Move(transform))
            : DeferredGradient is { Anchored: true } ? new SvgResolvedPaint(DeferredGradient.Move(transform))
            : this;
    }

    private partial struct SvgPaintContext {
        internal readonly SvgResolvedPaint FillPaint =>
            new SvgResolvedPaint(Fill, FillGradient, FillRadialGradient, FillDeferredGradient, FillPattern, FillPatternAnchor);

        internal readonly SvgResolvedPaint StrokePaint =>
            new SvgResolvedPaint(Stroke, StrokeGradient, StrokeRadialGradient, StrokeDeferredGradient, StrokePattern, StrokePatternAnchor);

        internal readonly SvgResolvedPaint ResolveContextPaint(string keyword) =>
            keyword.Equals("context-fill", StringComparison.OrdinalIgnoreCase) ? ContextFill : ContextStroke;

        /// <summary>Keeps the paint of outer elements in place inside a drawing whose content is shown with a transform.</summary>
        internal void EnterDrawing(OfficeTransform placement) {
            if (!placement.TryInvert(out OfficeTransform inverse)) return;
            SetFill(FillPaint.Move(inverse));
            SetStroke(StrokePaint.Move(inverse));
            ContextFill = ContextFill.Move(inverse);
            ContextStroke = ContextStroke.Move(inverse);
        }
    }

    private sealed partial class SvgGradientDefinition {
        /// <summary>True when the coordinates are those of the drawing and not of the painted shape.</summary>
        internal bool Anchored { get; private set; }

        internal static SvgGradientDefinition FromBox(OfficeLinearGradient gradient) {
            SvgGradientDefinition definition = Linear(Number(gradient.StartX), Number(gradient.StartY), Number(gradient.EndX), Number(gradient.EndY),
                gradient.Stops, userSpaceOnUse: false, OfficeTransform.Identity, OfficeGradientSpreadMode.Pad);
            definition.ColorInterpolation = gradient.ColorInterpolation;
            return definition;
        }

        internal static SvgGradientDefinition FromBox(OfficeRadialGradient gradient) {
            SvgGradientDefinition definition = Radial(Number(gradient.StartX), Number(gradient.StartY), Number(gradient.StartRadiusX),
                Number(gradient.EndX), Number(gradient.EndY), Number(gradient.EndRadiusX),
                gradient.Stops, userSpaceOnUse: false, OfficeTransform.Identity, OfficeGradientSpreadMode.Pad);
            definition.ColorInterpolation = gradient.ColorInterpolation;
            return definition;
        }

        internal SvgGradientDefinition Anchor(SvgPaintAnchor anchor) {
            var anchored = (SvgGradientDefinition)MemberwiseClone();
            OfficePoint first = ResolvePoint(X1, Y1, anchor.ViewWidth, anchor.ViewHeight, anchor.ViewX, anchor.ViewY);
            OfficePoint second = ResolvePoint(X2, Y2, anchor.ViewWidth, anchor.ViewHeight, anchor.ViewX, anchor.ViewY);
            double diagonal = NormalizedSvgDiagonal(anchor.ViewWidth, anchor.ViewHeight);
            (anchored.X1, anchored.Y1, anchored.Radius1) = (Number(first.X), Number(first.Y), Number(ResolveRadius(Radius1, diagonal, UserSpaceOnUse)));
            (anchored.X2, anchored.Y2, anchored.Radius2) = (Number(second.X), Number(second.Y), Number(ResolveRadius(Radius2, diagonal, UserSpaceOnUse)));
            OfficeTransform placement = UserSpaceOnUse || anchor.Box is not { } box
                ? OfficeTransform.Translate(-anchor.ViewX, -anchor.ViewY)
                : OfficeTransform.Scale(box.Right - box.Left, box.Bottom - box.Top).Then(OfficeTransform.Translate(box.Left, box.Top));
            anchored.GradientTransform = GradientTransform.Then(placement).Then(anchor.Transform);
            anchored.UserSpaceOnUse = true;
            anchored.Anchored = true;
            return anchored;
        }

        internal SvgGradientDefinition Move(OfficeTransform transform) {
            var moved = (SvgGradientDefinition)MemberwiseClone();
            moved.GradientTransform = GradientTransform.Then(transform);
            return moved;
        }

        private static SvgGradientCoordinate Number(double value) => new SvgGradientCoordinate(value, isPercentage: false);
    }
}
