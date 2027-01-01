using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Measures layout overflow without treating shadows or glyph ink as box geometry.</summary>
internal static class HtmlRenderScrollableOverflow {
    internal static double MeasureRight(IReadOnlyList<HtmlRenderVisual> visuals, CancellationToken cancellationToken,
        double absoluteOverflowCap = double.PositiveInfinity) =>
        Measure(visuals, OfficeTransform.Identity, new List<Clip>(), cancellationToken, absoluteOverflowCap, right: 0D);

    private static double Measure(IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform,
        List<Clip> clips, CancellationToken cancellationToken, double absoluteOverflowCap, double right) {
        foreach (HtmlRenderVisual visual in visuals) {
            cancellationToken.ThrowIfCancellationRequested();
            // Generated stationery occupies the reserved page margins. Its
            // text, images and running snapshots do not widen the body flow.
            if (visual is HtmlRenderSemanticGroup { Role: HtmlRenderSemanticGroupRole.Artifact } margin
                && margin.Source?.StartsWith("@page @", StringComparison.Ordinal) == true) continue;
            if (visual.PaintProjectionIdentity is HtmlRenderLayoutEngine.ColumnBoxPart { IsBesideColumns: true }) continue;
            OfficeTransform current = visual is HtmlRenderEffectGroup effect ? effect.Transform.Then(transform) : transform;
            IReadOnlyList<HtmlRenderVisual>? children = Children(visual);
            bool addedClip = false;
            if (visual is HtmlRenderClipGroup { IsViewportOverflow: false } rectangle && current.TryInvert(out OfficeTransform inverse)) {
                clips.Add(new Clip(inverse, rectangle.ClipX, rectangle.ClipY,
                    rectangle.ClipWidth, rectangle.ClipHeight, rectangle.ClipHorizontal, rectangle.ClipVertical));
                addedClip = true;
            } else if (visual is HtmlRenderPathClipGroup path && current.TryInvert(out OfficeTransform pathInverse)) {
                // Path bounds conservatively limit layout overflow; arbitrary path holes do not
                // change the underlying scrollable box geometry.
                clips.Add(new Clip(pathInverse, path.ClipX, path.ClipY, path.Width, path.Height, true, true));
                addedClip = true;
            }
            if (children != null) {
                right = Measure(children, current, clips, cancellationToken, absoluteOverflowCap, right);
            } else if (visual is HtmlRenderLayoutBox { BoxDecoration: null } || visual is HtmlRenderText { IsPaintOnly: false } || visual is HtmlRenderImage
                || visual is HtmlRenderDrawing || visual is HtmlRenderFormField) {
                OfficePoint topLeft = current.TransformPoint(new OfficePoint(visual.X, visual.Y));
                OfficePoint topRight = current.TransformPoint(new OfficePoint(visual.X + visual.Width, visual.Y));
                OfficePoint bottomRight = current.TransformPoint(new OfficePoint(visual.X + visual.Width, visual.Y + visual.Height));
                OfficePoint bottomLeft = current.TransformPoint(new OfficePoint(visual.X, visual.Y + visual.Height));
                // Clipping only shrinks a box, so one that ends inside the measured extent cannot widen it.
                if (topLeft.X <= right && topRight.X <= right && bottomRight.X <= right && bottomLeft.X <= right) continue;
                bool absolutePrintBox = visual is HtmlRenderLayoutBox { IsAbsolutePrintOverflow: true };
                var polygon = new List<OfficePoint> { topLeft, topRight, bottomRight, bottomLeft };
                foreach (Clip clip in clips) {
                    if (clip.Horizontal && !absolutePrintBox) {
                        polygon = Cut(polygon, clip, horizontal: true, upper: false);
                        polygon = Cut(polygon, clip, horizontal: true, upper: true);
                    }
                    if (clip.Vertical) {
                        polygon = Cut(polygon, clip, horizontal: false, upper: false);
                        polygon = Cut(polygon, clip, horizontal: false, upper: true);
                    }
                    if (polygon.Count == 0) break;
                }
                foreach (OfficePoint point in polygon) right = Math.Max(right,
                    absolutePrintBox ? Math.Min(point.X, absoluteOverflowCap) : point.X);
            }
            if (addedClip) clips.RemoveAt(clips.Count - 1);
        }
        return right;
    }

    private static List<OfficePoint> Cut(List<OfficePoint> polygon, Clip clip, bool horizontal, bool upper) {
        var result = new List<OfficePoint>();
        if (polygon.Count == 0) return result;
        OfficePoint previous = polygon[polygon.Count - 1];
        double previousDistance = clip.Distance(previous, horizontal, upper);
        foreach (OfficePoint point in polygon) {
            double distance = clip.Distance(point, horizontal, upper);
            if ((distance >= 0D) != (previousDistance >= 0D)) {
                double ratio = previousDistance / (previousDistance - distance);
                result.Add(new OfficePoint(previous.X + (point.X - previous.X) * ratio,
                    previous.Y + (point.Y - previous.Y) * ratio));
            }
            if (distance >= 0D) result.Add(point);
            previous = point;
            previousDistance = distance;
        }
        return result;
    }

    /// <summary>Removes temporary geometry while preserving semantic ownership, clips and fonts.</summary>
    internal static IReadOnlyList<HtmlRenderVisual> RemoveLayoutBoxes(IReadOnlyList<HtmlRenderVisual> visuals,
        CancellationToken cancellationToken) {
        // Subtrees without temporary geometry keep their list, so nothing is copied for them.
        List<HtmlRenderVisual>? result = null;
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            cancellationToken.ThrowIfCancellationRequested();
            if (visual is HtmlRenderLayoutBox) { result ??= Retain(index); continue; }
            HtmlRenderPackedVisuals.Writer? packer = null;
            if (visual is HtmlRenderSemanticGroup { HoldsPackedVisuals: true } row) visual = row.Unpack(out packer);
            IReadOnlyList<HtmlRenderVisual>? children = Children(visual);
            IReadOnlyList<HtmlRenderVisual>? retained = children == null ? null : RemoveLayoutBoxes(children, cancellationToken);
            if (children != null && !ReferenceEquals(children, retained)) {
                result ??= Retain(index);
                // A temporary layout-only paint projection must not leave an
                // empty clip/effect operation in the exported scene. Semantic,
                // logical, navigation and form owners retain their own meaning.
                if (children.Count > 0 && retained!.Count == 0
                    && visual is HtmlRenderClipGroup or HtmlRenderPathClipGroup or HtmlRenderEffectGroup) continue;
                HtmlRenderVisual projected = visual.ProjectPaintChildren(retained!, 0D, 0D, visual.PaintOrder);
                result.Add(packer != null ? ((HtmlRenderSemanticGroup)projected).Pack(packer) : projected);
            } else result?.Add(visuals[index]);
        }
        return result ?? visuals;

        List<HtmlRenderVisual> Retain(int count) {
            var retained = new List<HtmlRenderVisual>(visuals.Count);
            for (int index = 0; index < count; index++) retained.Add(visuals[index]);
            return retained;
        }
    }

    private static IReadOnlyList<HtmlRenderVisual>? Children(HtmlRenderVisual visual) => visual switch {
        HtmlRenderClipGroup clip => clip.Visuals,
        HtmlRenderPathClipGroup path => path.Visuals,
        HtmlRenderEffectGroup effect => effect.Visuals,
        HtmlRenderSemanticGroup semantic => semantic.Visuals,
        HtmlRenderLogicalTextGroup logical => logical.Visuals,
        HtmlRenderLayoutRegion region => region.Visuals,
        HtmlRenderFormField form => form.Visuals,
        _ => null
    };

    private readonly struct Clip {
        private readonly OfficeTransform _inverse;
        private readonly double _x, _y, _width, _height;
        internal Clip(OfficeTransform inverse, double x, double y, double width, double height, bool horizontal, bool vertical) {
            _inverse = inverse; _x = x; _y = y; _width = width; _height = height;
            Horizontal = horizontal; Vertical = vertical;
        }
        internal bool Horizontal { get; }
        internal bool Vertical { get; }
        internal double Distance(OfficePoint point, bool horizontal, bool upper) {
            OfficePoint local = _inverse.TransformPoint(point);
            double value = horizontal ? local.X : local.Y;
            double minimum = horizontal ? _x : _y;
            double maximum = minimum + (horizontal ? _width : _height);
            return upper ? maximum - value : value - minimum;
        }
    }
}
