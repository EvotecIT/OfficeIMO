namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static void AddThreeDWalls(ThreeDSpace space, OfficeChartStyle style, OfficeChartLayout layout, OfficeChartSnapshot snapshot, ValueRange range,
        IReadOnlyList<double> majorTicks, IReadOnlyList<double> minorTicks) {
        double height = space.Height, depth = space.Depth, back = space.BackWall, side = space.SideWall, front = space.Front;
        var center = new OfficeChartSpacePoint(0.5D, height / 2D, depth / 2D);
        // The insides of the walls and the floor face the chart; from below the floor is seen through.
        Wall(space.View.Floor, Point(0D, 0D, 0D), Point(1D, 0D, 0D), Point(1D, 0D, depth), Point(0D, 0D, depth));
        Wall(space.View.SideWall, Point(side, 0D, 0D), Point(side, height, 0D), Point(side, height, depth), Point(side, 0D, depth));
        Wall(space.View.BackWall, Point(0D, 0D, back), Point(1D, 0D, back), Point(1D, height, back), Point(0D, height, back));

        if (GetShowValueMinorGridLines(style))
            ValueLines(minorTicks, GetValueMinorGridLineColor(style), GetValueMinorGridLineWidth(style), GetValueMinorGridLineDashStyle(style));
        if (GetShowCategoryMinorGridLines(style))
            CategoryLines(true, GetCategoryMinorGridLineColor(style), GetCategoryMinorGridLineWidth(style), GetCategoryMinorGridLineDashStyle(style));
        if (GetShowCategoryGridLines(style))
            CategoryLines(false, GetCategoryGridLineColor(style), GetCategoryGridLineWidth(style), GetCategoryGridLineDashStyle(style));
        if (space.View.SeriesAxis?.GridLines is { } seriesLines && GetThreeDOutline(seriesLines) is { Color: OfficeColor seriesColor } seriesLine) {
            for (int row = 0; row <= space.Rows; row++) {
                double z = depth * row / space.Rows;
                space.Line(Point(0D, 0D, z), Point(1D, 0D, z), seriesColor, seriesLine.Width);
                space.Line(Point(side, 0D, z), Point(side, height, z), seriesColor, seriesLine.Width);
            }
        }
        if (GetShowValueGridLines(style))
            ValueLines(majorTicks, GetValueGridLineColor(style), GetValueGridLineWidth(style), GetValueGridLineDashStyle(style));

        OfficeChartSpacePoint Point(double x, double y, double z) => new(x, y, z);

        void Wall(OfficeChartPointStyle? look, params OfficeChartSpacePoint[] points) {
            if (look == null) return;
            OfficeChartSpacePoint normal = ThreeDSpace.GetNormal(points);
            if (normal.Dot(OfficeChartSpacePoint.Subtract(center, points[0])) < 0D) normal = normal.Scale(-1D);
            // A wall without a fill of its own shows the chart behind it.
            bool filled = look.FillColor.HasValue || look.FillGradient != null || look.Hatch != null;
            if (space.Camera.Faces(points[0], normal))
                space.Paint(points, normal, OfficeColor.Transparent, look, filled);
        }

        void ValueLines(IReadOnlyList<double> ticks, OfficeColor color, double width, OfficeStrokeDashStyle dash) {
            foreach (double tick in ticks) {
                double at = GetPlotRatio(tick, range.Min, range.Max);
                if (space.Horizontal) {
                    space.Line(Point(at, 0D, front), Point(at, 0D, back), color, width, dash);
                    space.Line(Point(at, 0D, back), Point(at, height, back), color, width, dash);
                } else {
                    space.Line(Point(side, at * height, front), Point(side, at * height, back), color, width, dash);
                    space.Line(Point(0D, at * height, back), Point(1D, at * height, back), color, width, dash);
                }
            }
        }

        void CategoryLines(bool minor, OfficeColor color, double width, OfficeStrokeDashStyle dash) {
            int intervals = GetCategoryIntervals(snapshot, layout);
            IReadOnlyList<double> fractions = GetDateTickFractions(snapshot, layout, 500D, space.Horizontal, minor) ??
                Enumerable.Range(0, (minor ? 2 : 1) * intervals + 1).Select(index => index / (double)((minor ? 2 : 1) * intervals)).ToArray();
            foreach (double fraction in fractions) {
                if (space.Horizontal) {
                    double y = (1D - fraction) * height;
                    space.Line(Point(side, y, front), Point(side, y, back), color, width, dash);
                    space.Line(Point(0D, y, back), Point(1D, y, back), color, width, dash);
                } else {
                    space.Line(Point(fraction, 0D, front), Point(fraction, 0D, back), color, width, dash);
                    space.Line(Point(fraction, 0D, back), Point(fraction, height, back), color, width, dash);
                }
            }
        }
    }

    private static void AddThreeDAxes(ThreeDSpace space, OfficeChartSnapshot snapshot, OfficeChartStyle style, OfficeChartLayout layout, ValueRange range,
        IReadOnlyList<double> majorTicks, IReadOnlyList<double> minorTicks, AxisCrossings crossings, bool percentLabels, bool valueLabelsHigh, IReadOnlyList<string> seriesNames) {
        double height = space.Height, front = space.Front, back = space.BackWall;
        (double axisSide, double upright) = GetUprightAxis(space, crossings);
        double crossing = space.Horizontal ? crossings.Vertical : crossings.Horizontal;
        bool inside = crossing > 0D && crossing < 1D;
        bool below = space.Camera.Direction.Y > 1E-9D;
        OfficeColor categoryColor = GetCategoryAxisColor(style), valueColor = GetValueAxisColor(style);
        double categoryWidth = GetCategoryAxisLineWidth(style), valueWidth = GetValueAxisLineWidth(style);
        OfficeStrokeDashStyle categoryDash = GetCategoryAxisLineDashStyle(style), valueDash = GetValueAxisLineDashStyle(style);
        var floorStart = new OfficeChartSpacePoint(0D, 0D, front);
        var floorEnd = new OfficeChartSpacePoint(1D, 0D, front);
        var openStart = new OfficeChartSpacePoint(space.OpenSide, 0D, front);
        var openEnd = new OfficeChartSpacePoint(space.OpenSide, 0D, back);
        double fontSize = layout.AxisLabelFontSize.ToPoints();
        OfficeChartLayout valueLayout = WithValueAxisText(layout, space.Horizontal);
        OfficeChartStyle valueStyle = WithValueAxisText(style, layout, space.Horizontal);
        double uprightLength = Distance(space.Project(new OfficeChartSpacePoint(axisSide, 0D, upright)), space.Project(new OfficeChartSpacePoint(axisSide, height, upright)));

        // The value axis of horizontal bars moves up with its crossing: in front of the bars, or to the top of the back wall.
        bool valueInside = space.Horizontal && crossings.Horizontal > 0D && crossings.Horizontal < 1D, valueHigh = space.Horizontal && crossings.Horizontal >= 1D;
        (OfficeChartSpacePoint Start, OfficeChartSpacePoint End) GetValueEdge(bool high, bool atCrossing) {
            double level = high ? height : atCrossing ? crossings.Horizontal * height : 0D, depth = high ? back : front;
            return (new OfficeChartSpacePoint(0D, level, depth), new OfficeChartSpacePoint(1D, level, depth));
        }
        (OfficeChartSpacePoint Start, OfficeChartSpacePoint End) valueEdge = GetValueEdge(valueHigh, valueInside);
        bool valueEdgeShown = !below || valueInside || valueHigh;
        if (space.Horizontal && layout.ShowValueAxisLine && valueEdgeShown) space.Line(valueEdge.Start, valueEdge.End, valueColor, valueWidth, valueDash);

        // The edges of the floor belong to the category axis and to the axis along the depth.
        if (!below) {
            if (!space.Horizontal && layout.ShowCategoryAxisLine) space.Line(floorStart, floorEnd, categoryColor, categoryWidth, categoryDash);
            (OfficeColor? seriesColor, double seriesWidth) = GetThreeDOutline(space.View.SeriesAxis?.Line);
            // Without a series axis the edge along the depth goes with the category axis.
            if (space.View.SeriesAxis != null ? space.View.SeriesAxis.Line?.ShowOutline != false : layout.ShowCategoryAxisLine)
                space.Line(openStart, openEnd, seriesColor ?? AutomaticDepthAxisColor, seriesColor.HasValue ? seriesWidth : 1D);
        }
        if (inside && layout.ShowCategoryAxisLine) {
            OfficeChartSpacePoint from = space.Horizontal ? new OfficeChartSpacePoint(crossing, 0D, front) : new OfficeChartSpacePoint(0D, crossing * height, front);
            OfficeChartSpacePoint to = space.Horizontal ? new OfficeChartSpacePoint(crossing, height, front) : new OfficeChartSpacePoint(1D, crossing * height, front);
            space.Line(from, to, categoryColor, categoryWidth, categoryDash);
            if (!space.Horizontal && space.View.SeriesAxis != null)
                space.Line(new OfficeChartSpacePoint(space.OpenSide, crossing * height, front), new OfficeChartSpacePoint(space.OpenSide, crossing * height, back), categoryColor, categoryWidth, categoryDash);
        }
        bool uprightShown = space.Horizontal ? layout.ShowCategoryAxisLine : layout.ShowValueAxisLine;
        if (uprightShown && uprightLength > fontSize) {
            space.Line(new OfficeChartSpacePoint(axisSide, 0D, upright), new OfficeChartSpacePoint(axisSide, height, upright),
                space.Horizontal ? categoryColor : valueColor, space.Horizontal ? categoryWidth : valueWidth, space.Horizontal ? categoryDash : valueDash);
        }

        int count = snapshot.Data.Categories.Count, intervals = GetCategoryIntervals(snapshot, layout);
        IReadOnlyList<double> boundaries = GetDateTickFractions(snapshot, layout, 500D, space.Horizontal) ??
            Enumerable.Range(0, intervals + 1).Select(index => index / (double)intervals).ToArray();
        // The steps of a date axis may be far apart although its days are not.
        IReadOnlyList<double> GetMinorBoundaries(double length) {
            IReadOnlyList<double>? dates = GetDateTickFractions(snapshot, layout, 500D, space.Horizontal, minor: true);
            return MinimumTickMarkDistance * (dates?.Count ?? intervals) > length ? Array.Empty<double>()
                : dates ?? Enumerable.Range(0, intervals).Select(index => (index + 0.5D) / intervals).ToArray();
        }
        // Labels stand on the outer side of a wall, and to the left of an axis between the columns.
        double GetOutward(double side, double depth) => side > 0D && side < 1D ||
            space.Project(new OfficeChartSpacePoint(side, 0D, depth)).X <= space.Project(new OfficeChartSpacePoint(0.5D, 0D, space.Depth / 2D)).X ? -1D : 1D;
        double outward = GetOutward(axisSide, upright);
        if (uprightShown && uprightLength > fontSize) {
            IEnumerable<double> major = space.Horizontal ? boundaries.Select(item => 1D - item) : majorTicks.Select(tick => GetPlotRatio(tick, range.Min, range.Max));
            foreach (double at in major) Tick(new OfficeChartSpacePoint(axisSide, at * height, upright), outward, 0D, layout.VerticalAxisMajorTickMark, ThreeDTickLength, space.Horizontal);
            IEnumerable<double> minor = space.Horizontal ? GetMinorBoundaries(uprightLength).Select(item => 1D - item) : minorTicks.Select(tick => GetPlotRatio(tick, range.Min, range.Max));
            foreach (double at in minor) Tick(new OfficeChartSpacePoint(axisSide, at * height, upright), outward, 0D, layout.VerticalAxisMinorTickMark, ThreeDTickLength / 2D, space.Horizontal);
        }
        bool levelShown = space.Horizontal ? layout.ShowValueAxisLine : layout.ShowCategoryAxisLine;
        if (levelShown && (space.Horizontal ? valueEdgeShown : !below)) {
            OfficeChartSpacePoint start = space.Horizontal ? valueEdge.Start : new OfficeChartSpacePoint(0D, inside ? crossing * height : 0D, front);
            foreach (double at in space.Horizontal ? majorTicks.Select(tick => GetPlotRatio(tick, range.Min, range.Max)) : boundaries)
                Tick(new OfficeChartSpacePoint(at, start.Y, start.Z), 0D, valueHigh ? -1D : 1D, layout.HorizontalAxisMajorTickMark, ThreeDTickLength, !space.Horizontal);
            foreach (double at in space.Horizontal ? minorTicks.Select(tick => GetPlotRatio(tick, range.Min, range.Max)) : GetMinorBoundaries(Distance(space.Project(floorStart), space.Project(floorEnd))))
                Tick(new OfficeChartSpacePoint(at, start.Y, start.Z), 0D, valueHigh ? -1D : 1D, layout.HorizontalAxisMinorTickMark, ThreeDTickLength / 2D, !space.Horizontal);
        }

        if (layout.ShowValueAxis && layout.ShowValueAxisLabels) {
            double? unit = space.Horizontal ? layout.HorizontalAxisDisplayUnitDivisor : layout.VerticalAxisDisplayUnitDivisor;
            // High labels stand on the right, or above the back wall.
            double labelSide = valueLabelsHigh ? 1D : layout.VerticalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo ? axisSide : 0D;
            (OfficeChartSpacePoint Start, OfficeChartSpacePoint End) labelEdge = GetValueEdge(valueLabelsHigh, valueInside && layout.HorizontalAxisTickLabelPosition == OfficeChartAxisTickLabelPosition.NextTo);
            double labelDepth = labelSide == axisSide ? upright : GetCornerDepth(space, labelSide);
            string? format = space.Horizontal ? layout.HorizontalAxisNumberFormat : layout.VerticalAxisNumberFormat;
            List<(string, OfficePoint)> values = majorTicks.Select(tick => {
                double at = GetPlotRatio(tick, range.Min, range.Max);
                return (FormatAxisLabel(GetAxisSourceValue(tick, layout, space.Horizontal), layout, percentLabels, format, unit),
                    space.Project(!space.Horizontal ? new OfficeChartSpacePoint(labelSide, at * height, labelDepth)
                        : new OfficeChartSpacePoint(at, labelEdge.Start.Y, labelEdge.Start.Z)));
            }).ToList();
            string? units = space.Horizontal ? layout.HorizontalAxisDisplayUnitLabel : layout.VerticalAxisDisplayUnitLabel;
            if (space.Horizontal) AddEdgeLabels(values, valueLabelsHigh ? -4D - GetAxisLabelBoxHeight(valueLayout) : 4D, labelEdge.Start, labelEdge.End, valueLayout, valueStyle);
            // Seen from above the values lie on top of each other.
            else if (uprightLength > valueLayout.AxisLabelFontSize.ToPoints()) AddSideLabels(values, GetOutward(labelSide, labelDepth), valueLayout, valueStyle);
            if ((space.Horizontal ? layout.HorizontalUnit : layout.VerticalUnit) is { } unitLabel && values.Count > 0 &&
                CreateUnitBlock(unitLabel, !space.Horizontal, space.Drawing.Width, space.Drawing.Height) is { } block) {
                OfficePoint end = values[values.Count - 1].Item2;
                double labels = values.Max(value => MeasureAxisLabelWidth(value.Item1, valueLayout)) + 4D + UnitLabelGap, box = GetAxisLabelBoxHeight(valueLayout);
                if (space.Horizontal) AddUnitBlock(space.Drawing, block, end.X - HorizontalUnitInset - block.Width, valueLabelsHigh ? end.Y - 5D - box - block.Height : end.Y + 4D + box, valueStyle);
                else AddUnitBlock(space.Drawing, block, GetOutward(labelSide, labelDepth) > 0D ? end.X + labels : end.X - labels - block.Width, end.Y + VerticalUnitInset, valueStyle);
            } else if (!string.IsNullOrWhiteSpace(units) && values.Count > 0) {
                OfficePoint last = values[values.Count - 1].Item2;
                double unitWidth = MeasureAxisLabelWidth(units, valueLayout) + 4D;
                AddAxisDisplayUnitLabel(space.Drawing, units, space.Horizontal ? last.X - unitWidth : Math.Max(0D, last.X - unitWidth / 2D),
                    space.Horizontal && !valueLabelsHigh ? last.Y + 4D + GetAxisLabelBoxHeight(valueLayout) : space.Horizontal ? last.Y - 4D - 2D * GetAxisLabelBoxHeight(valueLayout) : last.Y - 1.5D * GetAxisLabelBoxHeight(valueLayout), unitWidth, valueStyle, valueLayout, OfficeAlignment.Center);
            }
        }

        if (layout.ShowCategoryAxis && layout.ShowCategoryAxisLabels && !(space.View.RightAngles && ReplacesCategoryLabels(snapshot, layout)) && (space.Horizontal ? uprightLength > fontSize : !below)) {
            OfficeChartAxisTickLabelPosition position = space.Horizontal ? layout.VerticalAxisTickLabelPosition : layout.HorizontalAxisTickLabelPosition;
            double at = inside && position == OfficeChartAxisTickLabelPosition.NextTo ? crossing : position == OfficeChartAxisTickLabelPosition.High ? 1D : 0D;
            var names = new List<(string, OfficePoint)>();
            if (layout.PlotDetails?.DateSlots is { } dates) {
                double length = space.Horizontal ? uprightLength : Distance(space.Project(floorStart), space.Project(floorEnd));
                double offset = UsesTickMarkCategoryPoints(snapshot, layout) ? 0D : 0.5D;
                foreach (int slot in ThinLabels(dates, length / intervals, space.Horizontal, layout)) {
                    double share = (slot + offset) / intervals;
                    names.Add((dates.GetLabel(slot), CategoryPoint(layout.ReverseCategoryAxis ? 1D - share : share, at)));
                }
            } else {
                for (int category = 0; category < count; category++)
                    names.Add((FormatCategoryAxisLabel(snapshot.Data.Categories[category], layout, category), CategoryPoint(GetThreeDCategory(space, snapshot, layout, category), at)));
            }
            int stride = GetCategoryLabelStride(count, space.Horizontal, layout);
            if (stride > 1 && layout.PlotDetails?.DateSlots == null) names = names.Where((_, index) => index % stride == 0).ToList();
            if (space.Horizontal) AddSideLabels(names, at >= 1D ? 1D : inside && at > 0D ? -1D : outward, layout, style);
            else AddEdgeLabels(names, 7D, floorStart, floorEnd, layout, style);
        }

        if (seriesNames.Count > 0 && !below) {
            bool points = space.View.Surface != null && seriesNames.Count > 1;
            AddEdgeLabels(seriesNames.Select((name, index) => {
                int slot = space.View.SeriesAxis?.Reversed == true ? seriesNames.Count - 1 - index : index;
                double share = points ? slot / (seriesNames.Count - 1D) : (slot + 0.5D) / seriesNames.Count;
                return (name, space.Project(new OfficeChartSpacePoint(space.OpenSide, 0D, share * space.Depth)));
            }).ToList(), 7D, openStart, openEnd, layout, style);
        }

        OfficePoint CategoryPoint(double category, double value) => space.Project(space.Horizontal
            ? value > 0D && value < 1D ? new OfficeChartSpacePoint(value, category * height, front) : new OfficeChartSpacePoint(value >= 1D ? 1D - axisSide : axisSide, category * height, upright)
            : new OfficeChartSpacePoint(category, value * height, value >= 1D ? back : front));

        void Tick(OfficeChartSpacePoint at, double x, double y, OfficeChartAxisTickMark mark, double length, bool category) {
            if (mark == OfficeChartAxisTickMark.None) return;
            OfficePoint point = space.Project(at);
            double outside = mark == OfficeChartAxisTickMark.Inside ? 0D : length, within = mark == OfficeChartAxisTickMark.Outside ? 0D : length;
            AddPointLine(space.Drawing, new[] { new OfficePoint(point.X - x * within, point.Y - y * within), new OfficePoint(point.X + x * outside, point.Y + y * outside) },
                category ? categoryColor : valueColor, category ? categoryWidth : valueWidth);
        }

        // Labels along an edge of the floor: below a flat one, beside a steep one.
        void AddEdgeLabels(List<(string Text, OfficePoint Point)> items, double distance, OfficeChartSpacePoint start, OfficeChartSpacePoint end, OfficeChartLayout text, OfficeChartStyle look) {
            items.RemoveAll(item => string.IsNullOrWhiteSpace(item.Text));
            if (items.Count == 0) return;
            OfficePoint first = items[0].Point, last = items[items.Count - 1].Point;
            double x = Math.Abs(last.X - first.X);
            OfficePoint from = space.Project(start), to = space.Project(end);
            if (Math.Abs(to.Y - from.Y) >= Math.Abs(to.X - from.X) * FlatEdgeSlope) {
                OfficePoint center = space.Project(new OfficeChartSpacePoint(0.5D, 0D, space.Depth / 2D));
                AddSideLabels(items, (first.X + last.X) / 2D >= center.X ? 1D : -1D, text, look);
                return;
            }
            double step = items.Count > 1 ? x / (items.Count - 1) : space.Drawing.Width;
            double widest = items.Max(item => MeasureAxisLabelWidth(item.Text, text)) + 4D;
            int stride = layout.PreventLabelOverlap && items.Count > 1 ? EnsureLabelStride(1, Math.Max(step, 1E-3D * widest), Math.Min(layout.CategoryAxisLabelWidth.ToPoints(), widest) + 2D) : 1;
            double room = Math.Max(Math.Min(layout.CategoryAxisLabelWidth.ToPoints(), widest), Math.Min(widest, step * stride - 2D));
            for (int index = 0; index < items.Count; index += stride)
                AddChartText(space.Drawing, items[index].Text, items[index].Point.X - room / 2D, items[index].Point.Y + distance, room, GetAxisLabelBoxHeight(text), text.AxisLabelFontSize.ToPoints(),
                    look.MutedTextColor, OfficeAlignment.Center, look, text.AxisTextFontFamily, text.AxisTextFontStyle);
        }

        void AddSideLabels(List<(string Text, OfficePoint Point)> items, double direction, OfficeChartLayout text, OfficeChartStyle look) {
            items.RemoveAll(item => string.IsNullOrWhiteSpace(item.Text));
            if (items.Count == 0) return;
            double box = GetAxisLabelBoxHeight(text), fontSize = text.AxisLabelFontSize.ToPoints();
            double step = items.Count > 1 ? Math.Abs(items[items.Count - 1].Point.Y - items[0].Point.Y) / (items.Count - 1) : double.MaxValue;
            int stride = items.Count > 1 ? EnsureLabelStride(1, Math.Max(step, 1E-3D * fontSize), LeastLabelDistance * fontSize) : 1;
            for (int index = 0; index < items.Count; index += stride) {
                OfficePoint point = items[index].Point;
                double width = Math.Max(1D, Math.Min(MeasureAxisLabelWidth(items[index].Text, text) + 4D, direction < 0D ? point.X - ThreeDLabelGap : space.Drawing.Width - point.X - ThreeDLabelGap));
                AddChartText(space.Drawing, items[index].Text, direction < 0D ? point.X - ThreeDLabelGap - width : point.X + ThreeDLabelGap, point.Y - box / 2D, width, box, fontSize,
                    look.MutedTextColor, direction < 0D ? OfficeAlignment.Right : OfficeAlignment.Left, look, text.AxisTextFontFamily, text.AxisTextFontStyle);
            }
        }
    }

    // Office draws the edge of the floor along the depth in this grey, unless the series axis has a colour of its own.
    private static readonly OfficeColor AutomaticDepthAxisColor = OfficeColor.FromRgb(137, 137, 137);

    private static double Distance(OfficePoint first, OfficePoint second) =>
        Math.Sqrt((first.X - second.X) * (first.X - second.X) + (first.Y - second.Y) * (first.Y - second.Y));
}
