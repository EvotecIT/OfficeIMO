namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    /// <summary>Builds the stroke in local coordinates before applying an affine transform to its outline.</summary>
    internal void StrokeTransformedContours(IReadOnlyList<OfficeFlattenedPathContour> contours, double width,
        OfficeStrokeLineCap cap, OfficeStrokeLineJoin join, double miterLimit, IReadOnlyList<double>? pattern,
        double offset, OfficeTransform transform, Func<double, double, OfficeColor> paint, bool hairline = false) {
        if (hairline && TryStrokeDeviceHairline(contours, cap, join, miterLimit, pattern, offset, transform, paint)) return;
        if (!transform.TryInvert(out OfficeTransform inverse)) {
            // Preserve the scene contract for collapsed transforms: keep the projected
            // centreline visible, while its fill has no two-dimensional area.
            var collapsed = new List<OfficeFlattenedPathContour>(contours.Count);
            foreach (var contour in contours) {
                var ring = new List<OfficePoint>(contour.Points.Count);
                foreach (OfficePoint point in contour.Points) ring.Add(transform.TransformPoint(point));
                collapsed.Add(new OfficeFlattenedPathContour(ring, contour.Closed));
            }
            StrokeContours(collapsed,width,cap,join,miterLimit,pattern,offset,paint, hairline: hairline);
            return;
        }
        double devicePixelsPerUnit = Math.Sqrt(Math.Abs(transform.M11 * transform.M22 - transform.M12 * transform.M21)) * DevicePixelsPerLogicalUnit;
        width = AdjustStrokeWidth(width, devicePixelsPerUnit, hairline);
        if (TryStrokeAdjustedContours(contours, width, cap, join, miterLimit, pattern, transform, paint)) return;
        // Contours remain logical until FillContourPaint applies the canvas axes.
        // Clip in that same space so a compressed axis retains its visible extent.
        var bounds = inverse.TransformRectangleBounds(0, 0, Width / CoordinateScaleX, Height / CoordinateScaleY);
        double pixelsPerUnit = Math.Sqrt(transform.M11*transform.M11 + transform.M12*transform.M12 + transform.M21*transform.M21 + transform.M22*transform.M22);
        var outlines = OfficeStrokeGeometry.Create(contours, width, cap, join, miterLimit, pattern, offset, pixelsPerUnit,
            bounds.Left, bounds.Top, bounds.Right, bounds.Bottom, _cancellationToken);
        var transformed = new List<IReadOnlyList<OfficePoint>>(outlines.Count);
        foreach (List<OfficePoint> outline in outlines) {
            for (int i = 0; i < outline.Count; i++) outline[i] = transform.TransformPoint(outline[i]);
            transformed.Add(outline);
        }
        FillContourPaint(transformed, OfficeFillRule.NonZero, paint);
        OfficeContourPool.Release(outlines);
    }

    /// <summary>Paints the union of all stroke pieces, including intersecting subpaths, once.</summary>
    internal void StrokeContours(IReadOnlyList<OfficeFlattenedPathContour> contours, double width,
        OfficeStrokeLineCap cap, OfficeStrokeLineJoin join, double miterLimit,
        IReadOnlyList<double>? dashPattern, double dashOffset, Func<double, double, OfficeColor> paint,
        bool resetDashPatternForEachSegment = false, bool hairline = false, bool fillDisjointGroups = false) {
        if (!IsFinite(width) || width <= 0D) return;
        if (hairline && TryStrokeDeviceHairline(contours, cap, join, miterLimit, dashPattern, dashOffset, OfficeTransform.Identity, paint, fillDisjointGroups)) return;
        width = AdjustStrokeWidth(width, DevicePixelsPerLogicalUnit, hairline);
        if (TryStrokeAdjustedContours(contours, width, cap, join, miterLimit, dashPattern, OfficeTransform.Identity, paint)) return;
        var outlines = OfficeStrokeGeometry.Create(contours, width, cap, join, miterLimit, dashPattern, dashOffset, 1D,
            0D, 0D, Width / CoordinateScaleX, Height / CoordinateScaleY, _cancellationToken, resetDashPatternForEachSegment);
        var fillContours = new List<IReadOnlyList<OfficePoint>>(outlines.Count);
        foreach (List<OfficePoint> outline in outlines) fillContours.Add(outline);
        if (fillDisjointGroups) FillDisjointContourGroups(fillContours, OfficeFillRule.NonZero, paint);
        else FillContourPaint(fillContours, OfficeFillRule.NonZero, paint);
        OfficeContourPool.Release(outlines);
    }

    private void StrokePolyline(IReadOnlyList<OfficePoint> points, OfficeColor color, double width,
        bool closed = false, IReadOnlyList<double>? pattern = null, double offset = 0D, bool reset = false) {
        if (color.A == 0 || points == null || points.Count == 0) return;
        StrokeContours(new[] { new OfficeFlattenedPathContour(points, closed) }, width,
            OfficeStrokeLineCap.Round, OfficeStrokeLineJoin.Round, 4D, pattern, offset, SolidPaint(color), reset);
    }

}
