namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private readonly struct ChartPlotBounds {
        internal ChartPlotBounds(double left, double top, double width, double height) {
            Left = left;
            Top = top;
            Width = width;
            Height = height;
        }

        internal double Left { get; }
        internal double Top { get; }
        internal double Width { get; }
        internal double Height { get; }

        internal bool Contains(OfficePoint point) =>
            point.X >= Left && point.X <= Left + Width &&
            point.Y >= Top && point.Y <= Top + Height;
    }

    private static bool HasExplicitValueBounds(OfficeChartLayout layout, OfficeChartAxisGroup? axisGroup,
        bool horizontalValueAxis = false) =>
        axisGroup == OfficeChartAxisGroup.Secondary
            ? layout.SecondaryValueAxis?.Minimum.HasValue == true || layout.SecondaryValueAxis?.Maximum.HasValue == true
            : horizontalValueAxis
                ? layout.HorizontalAxisMinimum.HasValue || layout.HorizontalAxisMaximum.HasValue
                : layout.VerticalAxisMinimum.HasValue || layout.VerticalAxisMaximum.HasValue;

    private static bool TryClipValueSegment(OfficePoint from, OfficePoint to, ValueRange range,
        ChartPlotBounds bounds, out OfficePoint start, out OfficePoint end) {
        start = default;
        end = default;
        double scale = Math.Max(1D, Math.Max(Math.Max(Math.Abs(from.Y), Math.Abs(to.Y)),
            Math.Max(Math.Abs(range.Min), Math.Abs(range.Max))));
        double y0 = from.Y / scale, y1 = to.Y / scale;
        double lower = range.Min / scale, upper = range.Max / scale;
        double delta = y1 - y0;
        double entry = 0D, exit = 1D;
        if (!Clip(-delta, y0 - lower, ref entry, ref exit) ||
            !Clip(delta, upper - y0, ref entry, ref exit)) return false;
        double width = to.X - from.X;
        double firstValue = entry == 0D ? from.Y : from.Y < range.Min ? range.Min : range.Max;
        double lastValue = exit == 1D ? to.Y : to.Y < range.Min ? range.Min : range.Max;
        start = new OfficePoint(from.X + width * entry,
            ToPlotY(firstValue, range.Min, range.Max, bounds.Top, bounds.Height));
        end = new OfficePoint(from.X + width * exit,
            ToPlotY(lastValue, range.Min, range.Max, bounds.Top, bounds.Height));
        return true;
    }

    /// <summary>Cuts a line at the edges of the plot. A line along an edge stays despite rounding.</summary>
    private static bool TryClipToPlot(OfficePoint from, OfficePoint to, ChartPlotBounds bounds, out OfficePoint start, out OfficePoint end) {
        const double tolerance = 1E-6D;
        start = from;
        end = to;
        double dx = to.X - from.X, dy = to.Y - from.Y, entry = 0D, exit = 1D;
        if (!Clip(-dx, from.X - bounds.Left + tolerance, ref entry, ref exit) || !Clip(dx, bounds.Left + bounds.Width - from.X + tolerance, ref entry, ref exit) ||
            !Clip(-dy, from.Y - bounds.Top + tolerance, ref entry, ref exit) || !Clip(dy, bounds.Top + bounds.Height - from.Y + tolerance, ref entry, ref exit)) return false;
        if (entry > 0D) start = new OfficePoint(from.X + dx * entry, from.Y + dy * entry);
        if (exit < 1D) end = new OfficePoint(from.X + dx * exit, from.Y + dy * exit);
        return true;
    }

    private static List<OfficePoint> ClipValuePolygon(List<OfficePoint> polygon,
        ValueRange range, ChartPlotBounds bounds) {
        polygon = ClipValueEdge(polygon, range.Min, keepGreater: true);
        polygon = ClipValueEdge(polygon, range.Max, keepGreater: false);
        for (int index = 0; index < polygon.Count; index++) {
            OfficePoint point = polygon[index];
            polygon[index] = new OfficePoint(point.X,
                ToPlotY(point.Y, range.Min, range.Max, bounds.Top, bounds.Height));
        }
        return polygon;
    }

    private static List<OfficePoint> ClipValueEdge(List<OfficePoint> polygon,
        double edge, bool keepGreater) {
        var clipped = new List<OfficePoint>();
        if (polygon.Count == 0) return clipped;
        OfficePoint previous = polygon[polygon.Count - 1];
        bool previousInside = keepGreater ? previous.Y >= edge : previous.Y <= edge;
        foreach (OfficePoint current in polygon) {
            bool currentInside = keepGreater ? current.Y >= edge : current.Y <= edge;
            if (currentInside != previousInside) {
                double scale = Math.Max(1D, Math.Max(Math.Abs(previous.Y),
                    Math.Max(Math.Abs(current.Y), Math.Abs(edge))));
                double from = previous.Y / scale, to = current.Y / scale;
                double fraction = (edge / scale - from) / (to - from);
                clipped.Add(new OfficePoint(previous.X + (current.X - previous.X) * fraction, edge));
            }
            if (currentInside) clipped.Add(current);
            previous = current;
            previousInside = currentInside;
        }
        return clipped;
    }

    private static void AddClippedValueLine(OfficeDrawing drawing,
        IReadOnlyList<OfficePoint> points, OfficeColor color, double strokeWidth,
        OfficeStrokeDashStyle dashStyle, ValueRange range, ChartPlotBounds bounds) {
        for (int index = 1; index < points.Count; index++)
            if (TryClipValueSegment(points[index - 1], points[index], range, bounds,
                    out OfficePoint start, out OfficePoint end) &&
                (start.X != end.X || start.Y != end.Y))
                AddPointLine(drawing, new[] { start, end }, color, strokeWidth, dashStyle);
    }

    private static void AddScatterPlotLine(OfficeDrawing drawing, System.Collections.Generic.IReadOnlyList<OfficePoint> points,
        OfficeColor color, double strokeWidth, OfficeStrokeDashStyle dashStyle, bool clipPlot,
        ValueRange xRange, ValueRange yRange, ChartPlotBounds bounds, OfficeStrokeLineJoin? join = null,
        OfficeStrokeLineCap? cap = null) {
        if (join.HasValue) {
            AddJoinedSeriesOutline(drawing, points, color, strokeWidth, dashStyle, join.Value,
                plotBounds: clipPlot ? bounds : null, valueRange: clipPlot ? yRange : null,
                xRange: clipPlot ? xRange : null, cap: cap);
            return;
        }
        if (!clipPlot) {
            AddPointLine(drawing, points, color, strokeWidth, dashStyle, cap);
            return;
        }
        for (int index = 1; index < points.Count; index++) {
            if (!TryClipScatterSegment(points[index - 1], points[index], xRange, yRange, bounds,
                    out OfficePoint start, out OfficePoint end)) continue;
            AddPointLine(drawing, new[] { start, end }, color, strokeWidth, dashStyle, cap);
        }
    }

    private static bool TryClipScatterSegment(OfficePoint from, OfficePoint to, ValueRange xRange,
        ValueRange yRange, ChartPlotBounds bounds, out OfficePoint start, out OfficePoint end) {
        start = default;
        end = default;
        // Parameter rounding loses the visible endpoint when a very distant point
        // is first: the entry fraction can round all the way to one. Clip from
        // the in-range endpoint so the small fraction remains representable.
        bool fromInside = from.X >= xRange.Min && from.X <= xRange.Max &&
            from.Y >= yRange.Min && from.Y <= yRange.Max;
        bool toInside = to.X >= xRange.Min && to.X <= xRange.Max &&
            to.Y >= yRange.Min && to.Y <= yRange.Max;
        if (!fromInside && toInside) {
            if (!TryClipScatterSegment(to, from, xRange, yRange, bounds,
                    out OfficePoint reversedStart, out OfficePoint reversedEnd)) return false;
            start = reversedEnd;
            end = reversedStart;
            return true;
        }
        double x0 = GetUnclampedPlotRatio(from.X, xRange.Min, xRange.Max);
        double y0 = GetUnclampedPlotRatio(from.Y, yRange.Min, yRange.Max);
        double x1 = GetUnclampedPlotRatio(to.X, xRange.Min, xRange.Max);
        double y1 = GetUnclampedPlotRatio(to.Y, yRange.Min, yRange.Max);
        if (double.IsNaN(x0) || double.IsNaN(y0) || double.IsNaN(x1) || double.IsNaN(y1) ||
            double.IsInfinity(x0) || double.IsInfinity(y0) || double.IsInfinity(x1) || double.IsInfinity(y1))
            return false;
        double dx = x1 - x0;
        double dy = y1 - y0;
        if (double.IsInfinity(dx) || double.IsInfinity(dy))
            return TryClipScatterOverflowSegment(from, to, xRange, yRange, bounds,
                out start, out end);
        double entry = 0D;
        double exit = 1D;
        if (!Clip(-dx, x0, ref entry, ref exit) || !Clip(dx, 1D - x0, ref entry, ref exit) ||
            !Clip(-dy, y0, ref entry, ref exit) || !Clip(dy, 1D - y0, ref entry, ref exit))
            return false;
        if (entry == exit && !fromInside && !toInside)
            return TryClipScatterOverflowSegment(from, to, xRange, yRange, bounds,
                out start, out end);
        start = Map(x0 + entry * dx, y0 + entry * dy);
        end = Map(x0 + exit * dx, y0 + exit * dy);
        if (start.X == end.X && start.Y == end.Y && !fromInside && !toInside)
            return TryClipScatterOverflowSegment(from, to, xRange, yRange, bounds,
                out start, out end);
        return true;

        OfficePoint Map(double x, double y) => new OfficePoint(
            bounds.Left + bounds.Width * Math.Max(0D, Math.Min(1D, x)),
            bounds.Top + bounds.Height * (1D - Math.Max(0D, Math.Min(1D, y))));
    }

    private static bool TryClipScatterOverflowSegment(OfficePoint from, OfficePoint to,
        ValueRange xRange, ValueRange yRange, ChartPlotBounds bounds,
        out OfficePoint start, out OfficePoint end) {
        start = default;
        end = default;
        // A difference of two finite opposite-sign values can overflow. Evaluate
        // the line at the four plot edges using separately scaled coordinates;
        // fractions near the middle of that enormous segment cannot distinguish
        // the two plot edges in ordinary double precision.
        double xScale = Math.Max(1D, Math.Max(Math.Abs(from.X), Math.Abs(to.X)));
        double yScale = Math.Max(1D, Math.Max(Math.Abs(from.Y), Math.Abs(to.Y)));
        double scaledX0 = from.X / xScale, scaledX1 = to.X / xScale;
        double scaledY0 = from.Y / yScale, scaledY1 = to.Y / yScale;
        var intersections = new List<OfficePoint>(4);

        double scaledDx = scaledX1 - scaledX0;
        if (scaledDx != 0D) {
            double slope = (scaledY1 - scaledY0) / scaledDx;
            double intercept = scaledY0 - slope * scaledX0;
            AddCandidate(xRange.Min, (intercept + slope * (xRange.Min / xScale)) * yScale);
            AddCandidate(xRange.Max, (intercept + slope * (xRange.Max / xScale)) * yScale);
        }
        double scaledDy = scaledY1 - scaledY0;
        if (scaledDy != 0D) {
            double slope = scaledDx / scaledDy;
            double intercept = scaledX0 - slope * scaledY0;
            AddCandidate((intercept + slope * (yRange.Min / yScale)) * xScale, yRange.Min);
            AddCandidate((intercept + slope * (yRange.Max / yScale)) * xScale, yRange.Max);
        }

        double longest = 0D;
        for (int i = 0; i < intersections.Count; i++)
            for (int j = i + 1; j < intersections.Count; j++) {
                double dx = intersections[j].X - intersections[i].X;
                double dy = intersections[j].Y - intersections[i].Y;
                double lengthSquared = dx * dx + dy * dy;
                if (lengthSquared <= longest) continue;
                longest = lengthSquared;
                start = intersections[i];
                end = intersections[j];
            }
        return longest > 0D;

        void AddCandidate(double x, double y) {
            if (double.IsNaN(x) || double.IsInfinity(x) ||
                double.IsNaN(y) || double.IsInfinity(y) ||
                x < xRange.Min || x > xRange.Max ||
                y < yRange.Min || y > yRange.Max) return;
            intersections.Add(new OfficePoint(
                bounds.Left + bounds.Width * ((x - xRange.Min) / (xRange.Max - xRange.Min)),
                bounds.Top + bounds.Height * (1D - (y - yRange.Min) / (yRange.Max - yRange.Min))));
        }
    }

    private static bool Clip(double p, double q, ref double entry, ref double exit) {
        if (p == 0D) return q >= 0D;
        double edge = q / p;
        if (p < 0D) {
            if (edge > exit) return false;
            if (edge > entry) entry = edge;
        } else {
            if (edge < entry) return false;
            if (edge < exit) exit = edge;
        }
        return true;
    }

    private static void AddClippedPlotGeometry(OfficeDrawing drawing, OfficeDrawing geometry,
        ChartPlotBounds bounds) {
        MoveShadowsBelow(geometry, 0);
        // The plot of a tiny chart reaches past the drawing.
        double left = Math.Max(0D, bounds.Left), top = Math.Max(0D, bounds.Top);
        double width = Math.Min(drawing.Width, bounds.Left + bounds.Width) - left, height = Math.Min(drawing.Height, bounds.Top + bounds.Height) - top;
        if (width > 0D && height > 0D) drawing.AddClippedDrawing(geometry, left, top, OfficeClipPath.Rectangle(width, height), -left, -top);
    }

    private static void AddClippedPlotGeometry(OfficeDrawing drawing, OfficeDrawing geometry,
        OfficeDrawing labels, ChartPlotBounds bounds) {
        AddClippedPlotGeometry(drawing, geometry, bounds);
        drawing.AddDrawing(labels, 0D, 0D);
    }
}
