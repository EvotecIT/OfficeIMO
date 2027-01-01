using System.Globalization;

namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // The light in the space of a 3-D chart and what remains without it, measured in PowerPoint's own output.
    private const double AmbientLight = 0.39D;
    private static readonly OfficeChartSpacePoint ThreeDLight = new(0.24D, 0.37D, -0.61D);
    // Lines flatter than this have their labels below instead of beside them.
    private const double FlatEdgeSlope = 0.66D;
    private const double ThreeDLabelGap = 6D;
    private const double ThreeDTickLength = 4D;
    // Measured in PowerPoint's own output: the least distance of two values along an upright 3-D axis.
    private const double ThreeDIntervalFontHeights = 1.47D;

    /// <summary>How much farther the titles of the axes stand from a 3-D chart than from a flat one.</summary>
    private const double ThreeDTitleGap = 6.5D;

    /// <summary>The room left of 3-D bars whose names stand elsewhere, which the first value and the tick marks need.</summary>
    private const double ThreeDBarInset = 12D;

    /// <summary>How far a title below the names of the series reaches into the room below the chart.</summary>
    private const double SeriesTitleDrop = 12D;
    private static readonly OfficeChartSpacePoint SurfaceLight = new(0.33D, 0.38D, -0.48D);
    private const double ThreeDTableGap = 30D;
    // Measured in Word's own output: the widest line of the title of a series axis as a share of the chart, that of all its lines, and its distance from the chart.
    private const double SeriesTitleShare = 0.194D;
    private const double SeriesTitleHeightShare = 0.8D;
    private const double SeriesTitleGap = 8D;
    private const double RibbonEdgeWidth = 1.5D;

    /// <summary>The space of a 3-D chart: its size, its view and where its walls stand.</summary>
    private sealed class ThreeDSpace {
        internal ThreeDSpace(OfficeDrawing drawing, OfficeChartThreeD view, bool horizontal, double height, double depth, int rows,
            double left, double top, double regionWidth, double regionHeight) {
            Drawing = drawing;
            View = view;
            Horizontal = horizontal;
            Height = height;
            Depth = depth;
            Rows = Math.Max(1, rows);
            OfficeChartSpacePoint direction = OfficeChartCamera.GetDirection(view);
            SideWall = direction.X <= 1E-9D ? 0D : 1D;
            BackWall = direction.Z >= -1E-9D ? depth : 0D;
            // Walls grow outwards by a share of the height, and have to fit the area as well.
            double side = height * (horizontal ? view.FloorThickness : view.SideWallThickness), back = height * view.BackWallThickness;
            OuterSide = SideWall > 0D ? 1D + side : -side;
            OuterBack = BackWall > 0D ? depth + back : -back;
            Bottom = -height * (horizontal ? view.SideWallThickness : view.FloorThickness);
            var corners = new List<OfficeChartSpacePoint>(8);
            foreach (double x in new[] { OpenSide, OuterSide })
                foreach (double y in new[] { Bottom, height })
                    foreach (double z in new[] { Front, OuterBack }) corners.Add(new OfficeChartSpacePoint(x, y, z));
            Camera = new OfficeChartCamera(view, corners, new OfficeChartSpacePoint(0.5D, height / 2D, depth / 2D), left, top, regionWidth, regionHeight);
            // The light comes from the side of the viewer; at right angles it stays where it is.
            Light = Camera.RightAngles ? ThreeDLight : new OfficeChartSpacePoint(
                direction.X <= 1E-9D ? ThreeDLight.X : -ThreeDLight.X, ThreeDLight.Y, direction.Z >= -1E-9D ? ThreeDLight.Z : -ThreeDLight.Z);
        }

        internal ThreeDTitle? SeriesTitle { get; set; }
        internal OfficeDrawing Drawing { get; }
        internal OfficeChartThreeD View { get; }
        internal OfficeChartCamera Camera { get; }
        internal bool Horizontal { get; }
        internal double Height { get; }
        internal double Depth { get; }
        internal int Rows { get; }
        internal OfficeChartSpacePoint Light { get; }

        /// <summary>Where the side wall (along x) and the back wall (along z) stand, and the open sides opposite them.</summary>
        internal double SideWall { get; }
        internal double BackWall { get; }
        internal double OpenSide => 1D - SideWall;
        internal double Front => Depth - BackWall;

        /// <summary>The outsides of thick walls and the underside of a thick floor.</summary>
        internal double OuterSide { get; }
        internal double OuterBack { get; }
        internal double Bottom { get; }

        /// <summary>The corner of the floor that is nearest to the viewer, below the open sides.</summary>
        internal OfficeChartSpacePoint OpenCorner => new(OpenSide, Bottom, Front);

        /// <summary>The formatting below and beside the plot. Horizontal bars turn the floor upright, as the side of their categories.</summary>
        internal OfficeChartPointStyle? BottomLook => Horizontal ? View.SideWall : View.Floor;
        internal OfficeChartPointStyle? SideLook => Horizontal ? View.Floor : View.SideWall;

        /// <summary>The point at shares of the category axis and the value axis and at a depth.</summary>
        internal OfficeChartSpacePoint At(double category, double value, double depth) =>
            Horizontal ? new OfficeChartSpacePoint(value, category * Height, depth) : new OfficeChartSpacePoint(category, value * Height, depth);

        internal OfficePoint Project(OfficeChartSpacePoint point) => Camera.Project(point);

        /// <summary>The depths between which a series stands that has a row of its own.</summary>
        internal (double Near, double Far) GetRow(int row) {
            double size = Depth / Rows, half = size / (1D + View.GapDepthPercent / 100D) / 2D;
            // Stacked series share the only row.
            if (Rows == 1) row = 0;
            int slot = View.SeriesAxis?.Reversed == true ? Rows - 1 - row : row;
            return ((slot + 0.5D) * size - half, (slot + 0.5D) * size + half);
        }

        internal OfficeColor Shade(OfficeColor color, OfficeChartSpacePoint normal) => Shade(color, normal, Light);

        /// <summary>The light on a surface stays with the viewer, whichever way the chart is turned.</summary>
        internal OfficeColor ShadeSurface(OfficeColor color, OfficeChartSpacePoint normal) => Shade(color, Camera.TurnDirection(normal), SurfaceLight);

        private static OfficeColor Shade(OfficeColor color, OfficeChartSpacePoint normal, OfficeChartSpacePoint from) {
            double light = AmbientLight + Math.Max(0D, normal.Normalize().Dot(from));
            return OfficeColor.FromRgba(Scale(color.R), Scale(color.G), Scale(color.B), color.A);

            byte Scale(byte channel) => (byte)Math.Min(255D, Math.Round(channel * light));
        }

        internal void Line(OfficeChartSpacePoint from, OfficeChartSpacePoint to, OfficeColor color, double width,
            OfficeStrokeDashStyle dash = OfficeStrokeDashStyle.Solid) {
            // A perspective draws lines thinner than they are stored.
            if (width > 0D && color.A > 0) AddPointLine(Drawing, new[] { Project(from), Project(to) }, color, width * (View.RightAngles ? 1D : 0.7D), dash);
        }

        /// <summary>Draws one side of a solid if it faces the viewer.</summary>
        internal void Face(IReadOnlyList<OfficeChartSpacePoint> points, OfficeChartSpacePoint inside, OfficeColor color, OfficeChartPointStyle? style, bool front = false) {
            OfficeChartSpacePoint normal = GetNormal(points);
            if (normal.Dot(OfficeChartSpacePoint.Subtract(points[0], inside)) < 0D) normal = normal.Scale(-1D);
            if (Camera.Faces(points[0], normal)) Paint(points, normal, color, style, front);
        }

        /// <summary>Draws a sheet without thickness from whichever side is seen.</summary>
        internal void Sheet(IReadOnlyList<OfficeChartSpacePoint> points, OfficeColor color, OfficeChartPointStyle? style) {
            OfficeChartSpacePoint normal = GetNormal(points);
            if (!Camera.Faces(points[0], normal)) normal = normal.Scale(-1D);
            Paint(points, normal, color, style, front: false);
        }

        internal void Paint(IReadOnlyList<OfficeChartSpacePoint> points, OfficeChartSpacePoint normal, OfficeColor color, OfficeChartPointStyle? style, bool front, bool surfaceLight = false) {
            OfficePoint[] projected = points.Select(Project).ToArray();
            // Patterns and gradients stay on the front; the other sides have their colour.
            if (style != null && front && style.HasDrawnFill) {
                AddStyledPointPolygon(Drawing, projected, color, style, null, 0.75D);
                return;
            }
            (OfficeColor? outline, double width) = GetThreeDOutline(style);
            OfficeColor? fill = style?.NoFill == true ? null : surfaceLight ? ShadeSurface(style?.FillColor ?? color, normal) : Shade(style?.FillColor ?? color, normal);
            if (fill.HasValue || outline.HasValue)
                AddPolygonShape(Drawing, projected, fill, outline, width, strokeLineJoin: style?.OutlineJoin ?? OfficeStrokeLineJoin.Round);
        }

        internal static OfficeChartSpacePoint GetNormal(IReadOnlyList<OfficeChartSpacePoint> points) {
            double x = 0D, y = 0D, z = 0D;
            for (int index = 0; index < points.Count; index++) {
                OfficeChartSpacePoint turn = points[index].Cross(points[(index + 1) % points.Count]);
                x += turn.X; y += turn.Y; z += turn.Z;
            }
            return new OfficeChartSpacePoint(x, y, z).Normalize();
        }
    }

    private static (OfficeColor? Color, double Width) GetThreeDOutline(OfficeChartPointStyle? style) {
        if (style == null || style.ShowOutline == false || style.ShowOutline != true && style.OutlineColor == null && style.OutlineWidth == null) return (null, 0D);
        double width = style.OutlineWidth?.ToPoints() ?? 0.75D;
        return (style.OutlineColor ?? OfficeColor.Black, width > 0D ? width : 0.75D);
    }

    /// <summary>The number of steps that fit the value axis as it is seen.</summary>
    private static OfficeChartLayout WithThreeDAxisSteps(OfficeChartSnapshot snapshot, OfficeChartStyle style, OfficeChartLayout layout, OfficeChartThreeD view, bool barChart,
        AxisCrossings crossings, double left, double top, double width, double height) {
        if (barChart || snapshot.Data.Categories.Count == 0 || snapshot.Data.Series.Count == 0) return layout;
        ThreeDSpace space = CreateThreeDSpace(new OfficeDrawing(1D, 1D), snapshot, style, layout, view, left, top, width, height);
        (double side, double at) = GetUprightAxis(space, crossings);
        double length = Distance(space.Project(new OfficeChartSpacePoint(side, 0D, at)), space.Project(new OfficeChartSpacePoint(side, space.Height, at)));
        double fontSize = WithValueAxisText(layout, horizontal: false).AxisLabelFontSize.ToPoints();
        // An axis that is seen from its end has no labels to make room for, and only bands to tell apart.
        return length <= fontSize ? layout with { PlotDetails = layout.PlotDetails! with { MaximumVerticalIntervals = 5 } }
            : layout with { PlotDetails = layout.PlotDetails! with { MaximumVerticalIntervals =
                (int)Math.Max(2D, Math.Min(MaximumOfficeAxisIntervals, Math.Floor(length / (fontSize * ThreeDIntervalFontHeights)))) } };
    }

    /// <summary>Where the upright axis stands: in front of the side wall, at the end of the back wall, or in front of the columns that it crosses.</summary>
    private static (double Side, double Depth) GetUprightAxis(ThreeDSpace space, AxisCrossings crossings) {
        if (!space.Horizontal && crossings.Vertical > 0D && crossings.Vertical < 1D) return (crossings.Vertical, space.Front);
        double side = crossings.Vertical >= 1D ? 1D : 0D;
        return (side, GetCornerDepth(space, side));
    }

    private static double GetCornerDepth(ThreeDSpace space, double side) => side == space.SideWall ? space.Front : space.BackWall;

    /// <summary>The title of the axis along the depth and the middle of its text on the page.</summary>
    private sealed record ThreeDTitle(IReadOnlyList<string> Lines, double CenterX, double CenterY, double Width, bool Upright);

    /// <summary>Places a chart in the area of its plot, with the title of its series axis outside it.</summary>
    private static ThreeDSpace CreateThreeDSpace(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartStyle style, OfficeChartLayout layout, OfficeChartThreeD view,
        double left, double top, double width, double height) {
        ThreeDSpace space = CreateUntitledThreeDSpace(drawing, snapshot, layout, view, left, top, width, height);
        if (!view.SeriesAlongDepth || view.SeriesAxis?.Title is not { } title) return space;
        OfficeChartLayout text = WithAxisTitleText(layout, style);
        double lineHeight = GetAxisTitleFontSize(layout) * AxisTitleLineHeight;
        string[] plain = GetAxisTitleLines(title);
        // Beside the chart the title breaks into narrow lines, below it there is room for all of it.
        bool beside = IsSteep(space.Project(space.OpenCorner), space.Project(space.OpenCorner with { Z = space.OuterBack })), upright = beside && view.SeriesAxis.TitleUpright;
        IReadOnlyList<string> lines = beside && !upright ? plain.SelectMany(line => WrapLabel(line, snapshot.Width.ToPoints() * SeriesTitleShare, null, item => MeasureAxisLabelWidth(item, text))).ToArray() : plain;
        int most = Math.Max(1, (int)(snapshot.Height.ToPoints() * SeriesTitleHeightShare / lineHeight));
        if (beside && !upright && lines.Count > most) lines = lines.Take(most - 1).Append(lines[most - 1] + " \u2026").ToArray();
        double across = lines.Max(line => MeasureAxisLabelWidth(line, text)), along = lines.Count * lineHeight;
        if (upright) (across, along) = (along, across);
        bool onLeft = space.Project(space.OpenCorner).X < space.Project(space.OpenCorner with { X = space.SideWall }).X;
        double inset = !beside ? 0D : view.RightAngles ? -1D : 0.018D * width;
        double room = Math.Min(beside ? width / 2D : height / 2D, (beside ? across + inset : along) + SeriesTitleGap + (view.RightAngles ? 3D : 0D));
        space = CreateUntitledThreeDSpace(drawing, snapshot, layout, view, beside && onLeft ? left + room : left, top, beside ? width - room : width, beside ? height : height - room);
        OfficePoint near = space.Project(space.OpenCorner), far = space.Project(space.OpenCorner with { Z = space.OuterBack });
        space.SeriesTitle = new ThreeDTitle(lines, !beside ? (near.X + far.X) / 2D : onLeft ? left + inset + across / 2D : left + width - inset - across / 2D,
            beside ? (near.Y + far.Y) / 2D : Math.Min(snapshot.Height.ToPoints(), top + height + SeriesTitleDrop) - along / 2D, upright ? along : across, upright);
        return space;
    }

    private static OfficeChartLayout WithAxisTitleText(OfficeChartLayout layout, OfficeChartStyle style) => layout with {
        AxisLabelFontSize = OfficeLength.Points(GetAxisTitleFontSize(layout)),
        AxisTextFontFamily = new[] { layout.AxisTitleFontFamily, layout.AxisTextFontFamily }.FirstOrDefault(family => !string.IsNullOrWhiteSpace(family)) ?? style.FontFamily,
        AxisTextFontStyle = layout.AxisTitleFontStyle ?? layout.AxisTextFontStyle
    };

    private static bool IsSteep(OfficePoint from, OfficePoint to) => Math.Abs(to.Y - from.Y) >= Math.Abs(to.X - from.X) * FlatEdgeSlope;

    /// <summary>Works out how high and how deep a chart is in units of its width, and places it in the area of its plot.</summary>
    private static ThreeDSpace CreateUntitledThreeDSpace(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartThreeD view,
        double left, double top, double width, double height) {
        int categoryCount = snapshot.Data.Categories.Count, seriesCount = snapshot.Data.Series.Count;
        bool horizontal = IsBarChart(snapshot.ChartType), bars = view.Surface == null && IsBarOrColumnChart(snapshot.ChartType), behind = view.SeriesAlongDepth;
        // The days of a date axis have no part in the depth, only the points.
        int intervals = GetCategoryIntervals(snapshot, layout.PlotDetails?.DateSlots == null ? layout : layout with { PlotDetails = layout.PlotDetails with { DateSlots = null } }), rows = behind ? seriesCount : 1;
        IReadOnlyList<string> seriesNames = GetSeriesAxisLabels(snapshot, view);
        double nameWidth = seriesNames.Count == 0 ? 0D : seriesNames.Max(name => MeasureAxisLabelWidth(name, layout));
        // The names of the series stand beside the open side, unless its edge runs across the page and they stand below.
        double nameRoom = Math.Min(width / 3D, Math.Max(0D, nameWidth - 10D));
        ThreeDSpace space = Create();
        if (nameRoom > 0D && IsSteep(space.Project(space.OpenCorner), space.Project(space.OpenCorner with { Z = space.OuterBack }))) {
            double turn = view.Rotation * Math.PI / 180D;
            if (Math.Sin(turn) * (view.RightAngles ? 1D : Math.Cos(turn)) < -1E-9D) left += nameRoom;
            width -= nameRoom;
            space = Create();
        }
        return space;

        ThreeDSpace Create() {
            double aspect = height / width, gap = rows - Math.Abs(rows - intervals) % 2D;
            double boxHeight = view.HeightPercent is double percent ? horizontal ? 100D / percent : percent / 100D
                : behind && !horizontal ? aspect / 2D * (1D + gap / Math.Max(1, categoryCount)) : aspect;
            // A row is as deep as a column is wide, with its share of the gap; those of lines, areas and surfaces are as deep as a category is wide.
            double share = bars ? (1D + view.GapDepthPercent / 100D) / (GetThreeDCluster(snapshot, view) + layout.BarGapWidthPercent / 100D) : 1D;
            double depth = (horizontal ? boxHeight : 1D) / intervals * share * rows * view.DepthPercent / 100D;
            return new ThreeDSpace(drawing, view, horizontal, Math.Max(1E-3D, Math.Min(100D, boxHeight)), Math.Max(1E-3D, Math.Min(100D, depth)), rows, left, top, width, height);
        }
    }

    /// <summary>The number of columns beside each other in one category.</summary>
    private static int GetThreeDCluster(OfficeChartSnapshot snapshot, OfficeChartThreeD view) =>
        view.SeriesAlongDepth || IsStacked(snapshot.ChartType) ? 1 : Math.Max(1, snapshot.Data.Series.Count);

    /// <summary>Draws the walls, axes, series and labels of a 3-D column, bar, line, area or surface chart, and returns its space.</summary>
    private static ThreeDSpace? AddThreeDPlot(OfficeDrawing drawing, OfficeChartSnapshot snapshot, OfficeChartStyle style, OfficeChartLayout layout,
        OfficeChartThreeD view, ValueRange range, IReadOnlyList<double> majorTicks, IReadOnlyList<double> minorTicks, AxisCrossings crossings, bool percentLabels, bool valueLabelsHigh,
        double left, double top, double width, double height, Action<OfficeChartPointPlacement>? pointRendered) {
        if (snapshot.Data.Categories.Count == 0 || snapshot.Data.Series.Count == 0) return null;
        ThreeDSpace space = CreateThreeDSpace(drawing, snapshot, style, layout, view, left, top, width, height);
        AddThreeDWalls(space, style, layout, snapshot, range, majorTicks, minorTicks);
        var labels = new List<Action>();
        if (view.Surface is { } surface) AddThreeDSurface(space, snapshot, layout, surface, range, GetSurfaceLevels(range, majorTicks));
        else if (IsBarOrColumnChart(snapshot.ChartType)) AddThreeDBars(space, snapshot, style, layout, range, labels, pointRendered);
        else if (IsAreaChart(snapshot.ChartType)) AddThreeDAreas(space, snapshot, style, layout, range, labels);
        else AddThreeDLines(space, snapshot, style, layout, range, labels);
        AddThreeDAxes(space, snapshot, style, layout, range, majorTicks, minorTicks, crossings, percentLabels, valueLabelsHigh, GetSeriesAxisLabels(snapshot, view));
        foreach (Action label in labels) label();
        // Office draws no trendlines and no error bars in a 3-D chart, but the equations of the trendlines.
        AddTrendlines(drawing, snapshot, range, range, hasSecondaryAxis: false, 0D, 0D, 1D, 1D, style, layout, space);
        return space;
    }

    private static bool IsStacked(OfficeChartType kind) => IsStackedBarOrColumnChart(kind) || IsPercentStackedBarOrColumnChart(kind) ||
        IsStackedAreaChart(kind) || IsPercentStackedAreaChart(kind) || IsStackedLineChart(kind) || IsPercentStackedLineChart(kind);

    private static bool IsPercentStacked(OfficeChartType kind) =>
        IsPercentStackedBarOrColumnChart(kind) || IsPercentStackedAreaChart(kind) || IsPercentStackedLineChart(kind);

    private static IReadOnlyList<string> GetSeriesAxisLabels(OfficeChartSnapshot snapshot, OfficeChartThreeD view) =>
        view.SeriesAxis?.ShowLabels != true || !view.SeriesAlongDepth ? Array.Empty<string>()
            : snapshot.Data.Series.Select((series, index) => string.IsNullOrWhiteSpace(series.Name) ? "Series " + (index + 1).ToString(CultureInfo.InvariantCulture) : series.Name).ToArray();

    /// <summary>The middle of a category as a share of the category axis, counted from the left or from the bottom.</summary>
    private static double GetThreeDCategory(ThreeDSpace space, OfficeChartSnapshot snapshot, OfficeChartLayout layout, int category) {
        int count = snapshot.Data.Categories.Count;
        if (!space.Horizontal) return GetCartesianCategoryPointX(snapshot, 0D, 1D, category, count, layout);
        int slot = GetHorizontalBarCategorySlotIndex(category, count, layout), intervals = GetCategoryIntervals(snapshot, layout);
        return 1D - (slot + (UsesTickMarkCategoryPoints(snapshot, layout) ? 0D : 0.5D)) / intervals;
    }

    /// <summary>Where the values of the series lie on the value axis, stacked where the chart stacks them; null for empty points.</summary>
    private static (double From, double To)?[][] GetThreeDValues(OfficeChartSnapshot snapshot, OfficeChartLayout layout, ValueRange range) {
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        int count = snapshot.Data.Categories.Count;
        bool stacked = IsStacked(snapshot.ChartType), percent = IsPercentStacked(snapshot.ChartType), areas = IsAreaChart(snapshot.ChartType);
        PercentStackedTotals totals = percent ? BuildPercentStackedTotals(series, count) : default;
        double baseline = GetClusteredBarBaseline(layout, IsBarChart(snapshot.ChartType), range);
        var positive = new double[count];
        var negative = new double[count];
        var result = new (double From, double To)?[series.Count][];
        for (int s = 0; s < series.Count; s++) {
            result[s] = new (double From, double To)?[count];
            for (int index = 0; index < count; index++) {
                if (!TryGetSeriesValue(series[s], index, out double value)) continue;
                if (!stacked) {
                    result[s][index] = (baseline, value);
                    continue;
                }
                if (percent) value = NormalizePercentStackedValue(totals, index, value);
                double[] sums = value < 0D ? negative : positive;
                double from = series[s].StackBases?[index] ?? sums[index];
                result[s][index] = (areas && s == 0 && series[s].StackBases == null ? baseline : from, from + value);
                sums[index] += value;
            }
        }
        return result;
    }

    private static OfficeColor GetThreeDPointColor(OfficeChartStyle style, IReadOnlyList<OfficeSeries> series, int index, int point) =>
        GetPointColor(series[index].PointColors, point, GetSeriesColor(style, series, index));

    private static void AddThreeDBars(ThreeDSpace space, OfficeChartSnapshot snapshot, OfficeChartStyle style, OfficeChartLayout layout, ValueRange range,
        List<Action> labels, Action<OfficeChartPointPlacement>? pointRendered) {
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        bool stacked = IsStacked(snapshot.ChartType);
        (double From, double To)?[][] values = GetThreeDValues(snapshot, layout, range);
        var stackEnds = new Dictionary<(int Category, bool Forward), double>();
        // Solids that narrow to the maximum end at the highest or lowest value of the chart, others at the end of their bar or stack.
        IEnumerable<double> ends = values.SelectMany(row => row).Where(item => item.HasValue).Select(item => item!.Value.To);
        double highest = ends.DefaultIfEmpty(0D).Max(), lowest = ends.DefaultIfEmpty(0D).Min();
        int cluster = GetThreeDCluster(snapshot, space.View);
        double size = 1D / GetCategoryIntervals(snapshot, layout) / (cluster + layout.BarGapWidthPercent / 100D);
        var solids = new List<(double Z, double Category, double Value, Action Draw)>();
        for (int s = 0; s < series.Count; s++) {
            OfficeSeries current = series[s];
            int slot = cluster > 1 ? layout.ReverseCategoryAxis ? cluster - 1 - s : s : 0;
            (double near, double far) = space.GetRow(s);
            for (int category = 0; category < categories.Count; category++) {
                if (!IsVisibleCategory(category, layout) || values[s][category] is not { } span) continue;
                double source = GetSourceSeriesValue(current, category, current.Values[category]);
                if (source == 0D && !ShouldShowDataLabel(layout, s, category)) continue;
                bool forward = span.To >= span.From;
                double start = GetPlotRatio(span.From, range.Min, range.Max), end = GetPlotRatio(span.To, range.Min, range.Max);
                double middle = GetThreeDCategory(space, snapshot, layout, category) + (slot - (cluster - 1) / 2D) * size;
                double depth = (near + far) / 2D;
                OfficeColor color = GetThreeDPointColor(style, series, s, category);
                OfficeChartPointStyle? point = GetPointStyle(current, category);
                OfficeChartSolid solid = current.LineDetails?.Solid ?? OfficeChartSolid.Box;
                double thickness = Math.Max(Math.Abs(end - start), 1E-3D), low = Math.Min(start, end);
                if (forward) end = start + thickness; else start = end + thickness;
                // As in a flat chart, a value of 1 on a logarithmic axis has no height.
                if (source != 0D && (current.Values[category] != 0D || Math.Abs(end - start) > 1E-3D)) {
                    double apex = solid is OfficeChartSolid.ConeToMaximum or OfficeChartSolid.PyramidToMaximum ? forward ? highest : lowest : span.To;
                    double root = span.From;
                    if (stacked) {
                        root = 0D;
                        if (solid is OfficeChartSolid.Cone or OfficeChartSolid.Pyramid) {
                            if (!stackEnds.TryGetValue((category, forward), out apex)) {
                                apex = span.To;
                                foreach (var row in values)
                                    if (row[category] is { } part && part.To >= part.From == forward)
                                        apex = forward ? Math.Max(apex, part.To) : Math.Min(apex, part.To);
                                stackEnds.Add((category, forward), apex);
                            }
                        }
                    }
                    double fromSize = GetTaper(solid, span.From, root, apex), toSize = GetTaper(solid, span.To, root, apex);
                    solids.Add((space.Camera.GetFarness(2, depth), space.Camera.GetFarness(space.Horizontal ? 1 : 0, middle * (space.Horizontal ? space.Height : 1D)),
                        space.Camera.GetFarness(space.Horizontal ? 0 : 1, (start + end) / 2D * (space.Horizontal ? 1D : space.Height)),
                        () => AddThreeDSolid(space, solid, middle, size / 2D, depth, (far - near) / 2D, start, end, fromSize, toSize, color, point)));
                }
                double front = space.BackWall > 0D ? near : far;
                OfficePoint[] face = { space.Project(space.At(middle - size / 2D, start, front)), space.Project(space.At(middle + size / 2D, start, front)),
                    space.Project(space.At(middle + size / 2D, end, front)), space.Project(space.At(middle - size / 2D, end, front)) };
                double left = face.Min(item => item.X), top = face.Min(item => item.Y);
                double width = Math.Max(1D, face.Max(item => item.X) - left), height = Math.Max(1D, face.Max(item => item.Y) - top);
                if (source != 0D) pointRendered?.Invoke(new OfficeChartPointPlacement(left, top, width, height, current.Name, categories[category], null, source));
                int seriesIndex = s, pointIndex = category;
                labels.Add(() => AddOfficeBarLabel(space.Drawing, snapshot, layout, style, categories[pointIndex], current, color, left, top, width, height,
                    seriesIndex, pointIndex, space.Horizontal, forward, stacked));
            }
        }
        foreach ((_, _, _, Action draw) in solids.OrderByDescending(item => item.Z).ThenByDescending(item => item.Category).ThenByDescending(item => item.Value)) draw();
    }

    private static double GetTaper(OfficeChartSolid solid, double value, double root, double apex) =>
        solid is OfficeChartSolid.Box or OfficeChartSolid.Cylinder || apex == root || double.IsInfinity(apex - root) ? 1D : Math.Max(0D, Math.Min(1D, (apex - value) / (apex - root)));

    private static void AddThreeDLines(ThreeDSpace space, OfficeChartSnapshot snapshot, OfficeChartStyle style, OfficeChartLayout layout, ValueRange range, List<Action> labels) {
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        (double From, double To)?[][] values = GetThreeDValues(snapshot, layout, range);
        foreach (int s in GetRowsFromBack(space, series.Count)) {
            (double near, double far) = space.GetRow(s);
            OfficeColor color = GetSeriesColor(style, series, s);
            var points = new List<(int Index, double Category, double Value)?>();
            foreach (int category in GetCategoryOrder(categories.Count, layout))
                points.Add(values[s][category] is { } span
                    ? (category, LimitRatio(GetThreeDCategory(space, snapshot, layout, category)), GetSpaceRatio(span.To, range.Min, range.Max)) : null);
            if (layout.BlankDisplay == OfficeChartBlankDisplay.Span) points.RemoveAll(item => item == null);
            double front = space.BackWall > 0D ? near : far;
            var strips = new List<(double Farness, Action Draw)>();
            for (int index = 1; index < points.Count; index++) {
                if (points[index - 1] is not { } from || points[index] is not { } to || !TryClipToRatios(ref from, ref to)) continue;
                // The fill and the line of a ribbon are apart from the paint of a flat line. PowerPoint draws its border solid, whatever dashes are stored.
                OfficeChartPointStyle? point = OfficeChartPointStyle.Inherit(series[s].PointStyles is { } own && to.Index < own.Count ? own[to.Index] : null, series[s].LineDetails?.Ribbon);
                (OfficeColor? edge, double edgeWidth) = GetThreeDOutline(point);
                OfficeColor strip = point?.FillColor ?? GetPointColor(series[s].PointColors, to.Index, color);
                strips.Add((space.Camera.GetFarness(0, (from.Category + to.Category) / 2D), () => {
                    space.Sheet(new[] { space.At(from.Category, from.Value, near), space.At(to.Category, to.Value, near),
                        space.At(to.Category, to.Value, far), space.At(from.Category, from.Value, far) }, strip, point);
                    if (point?.NoFill != true || edge.HasValue)
                        space.Line(space.At(from.Category, from.Value, front), space.At(to.Category, to.Value, front), edge ?? strip, edge.HasValue ? edgeWidth : RibbonEdgeWidth);
                }));
            }
            foreach ((_, Action draw) in strips.OrderByDescending(item => item.Farness)) draw();
            if (layout.PlotDetails?.LineDropLines is { } dropLines)
                AddThreeDDropLines(space, dropLines, style, layout, range, front, points.Where(item => item.HasValue).Select(item => (item!.Value.Index, item.Value.Category, item.Value.Value)));
            int seriesIndex = s;
            foreach ((int Index, double Category, double Value)? item in points) {
                // As in a flat chart, a point outside a stored end of an axis has no label.
                if (item is not { } point || point.Value < 0D || point.Value > 1D || !IsVisibleCategory(point.Index, layout)) continue;
                labels.Add(() => AddOfficePointLabel(space.Drawing, snapshot, layout, style, categories[point.Index], series[seriesIndex], color,
                    space.Project(space.At(point.Category, point.Value, front)), seriesIndex, point.Index, snapshot.ChartType, 0D));
            }
        }
    }

    /// <summary>Joins points on the front of a row with the level at which the category axis crosses.</summary>
    private static void AddThreeDDropLines(ThreeDSpace space, OfficeChartPointStyle line, OfficeChartStyle style, OfficeChartLayout layout, ValueRange range, double front,
        IEnumerable<(int Index, double Category, double Value)> points) {
        double baseline = GetPlotRatio(GetClusteredBarBaseline(layout, space.Horizontal, range), range.Min, range.Max);
        foreach ((int index, double category, double value) in points)
            if (IsVisibleCategory(index, layout))
                space.Line(space.At(category, Math.Max(0D, Math.Min(1D, value)), front), space.At(category, baseline, front), line.OutlineColor ?? style.TextColor, line.OutlineWidth?.ToPoints() ?? 0.75D);
    }

    // A value that rounding moves off an end of the axis stays on it; others beyond the ends are cut later.
    private static double GetSpaceRatio(double value, double min, double max) => LimitRatio(GetUnclampedPlotRatio(value, min, max));

    // Values very far from the axis stay finite, so that they can be cut.
    private static double LimitRatio(double ratio) {
        double limited = Math.Max(0D, Math.Min(1D, ratio));
        return Math.Abs(ratio - limited) < 1E-9D ? limited : Math.Max(-1E9D, Math.Min(1E9D, ratio));
    }

    /// <summary>Cuts a part of a line where it leaves the axes, between the ratios 0 and 1; false when it lies outside.</summary>
    private static bool TryClipToRatios(ref (int Index, double Category, double Value) from, ref (int Index, double Category, double Value) to) {
        (int Index, double Category, double Value) first = from, last = to;
        double across = last.Category - first.Category, up = last.Value - first.Value, entry = 0D, exit = 1D;
        if (!Clip(-across, first.Category, ref entry, ref exit) || !Clip(across, 1D - first.Category, ref entry, ref exit) ||
            !Clip(-up, first.Value, ref entry, ref exit) || !Clip(up, 1D - first.Value, ref entry, ref exit)) return false;
        if (entry > 0D) from = (first.Index, first.Category + entry * across, LimitRatio(first.Value + entry * up));
        if (exit < 1D) to = (last.Index, first.Category + exit * across, LimitRatio(first.Value + exit * up));
        return true;
    }

    /// <summary>Cuts an area where it leaves the axes, between the ratios 0 and 1.</summary>
    private static List<(double Category, double Low, double High)> ClipToRatios(List<(double Category, double Low, double High)> run, OfficeChartLayout layout) {
        run = ClipToDateLimits(run.ConvertAll(item => new OfficePoint(item.Category, item.Low)), 0D, 1D, layout)
            .Zip(ClipToDateLimits(run.ConvertAll(item => new OfficePoint(item.Category, item.High)), 0D, 1D, layout), (low, high) => (low.X, low.Y, high.Y)).ToList();
        var result = new List<(double Category, double Low, double High)>(run.Count);
        for (int index = 0; index < run.Count; index++) {
            (double Category, double Low, double High) to = run[index];
            if (index > 0) {
                (double Category, double Low, double High) from = run[index - 1];
                // The edges bend where they reach an end of the axis.
                foreach (double share in new[] { (from.Low, to.Low, 0D), (from.Low, to.Low, 1D), (from.High, to.High, 0D), (from.High, to.High, 1D) }
                    .Where(edge => (edge.Item1 < edge.Item3) != (edge.Item2 < edge.Item3)).Select(edge => (edge.Item3 - edge.Item1) / (edge.Item2 - edge.Item1))
                    .Where(share => share > 0D && share < 1D).OrderBy(share => share))
                    result.Add((from.Category + share * (to.Category - from.Category), Limit(from.Low + share * (to.Low - from.Low)), Limit(from.High + share * (to.High - from.High))));
            }
            result.Add((to.Category, Limit(to.Low), Limit(to.High)));
        }
        return result;

        static double Limit(double ratio) => Math.Max(0D, Math.Min(1D, ratio));
    }

    private static IEnumerable<int> GetRowsFromBack(ThreeDSpace space, int count) =>
        Enumerable.Range(0, count).OrderByDescending(row => space.Camera.GetFarness(2, (space.GetRow(row).Near + space.GetRow(row).Far) / 2D));

    private static void AddThreeDAreas(ThreeDSpace space, OfficeChartSnapshot snapshot, OfficeChartStyle style, OfficeChartLayout layout, ValueRange range, List<Action> labels) {
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        (double From, double To)?[][] values = GetThreeDValues(snapshot, layout, range);
        bool above = space.Camera.Direction.Y <= 0D;
        int[] order = space.Rows > 1 ? GetRowsFromBack(space, series.Count).ToArray()
            : above ? Enumerable.Range(0, series.Count).ToArray() : Enumerable.Range(0, series.Count).Reverse().ToArray();
        var fronts = new List<Action>();
        foreach (int s in order) {
            (double near, double far) = space.GetRow(s);
            double front = space.BackWall > 0D ? near : far;
            OfficeColor color = GetSeriesColor(style, series, s);
            OfficeChartPointStyle? look = series[s].SeriesStyle;
            var runs = new List<List<(double Category, double Low, double High)>>();
            List<(double Category, double Low, double High)>? run = null;
            foreach (int category in GetCategoryOrder(categories.Count, layout)) {
                if (values[s][category] is not { } span) {
                    run = null;
                    continue;
                }
                if (run == null) runs.Add(run = new List<(double Category, double Low, double High)>());
                (double Category, double Low, double High) item = (LimitRatio(GetThreeDCategory(space, snapshot, layout, category)),
                    GetSpaceRatio(span.From, range.Min, range.Max), GetSpaceRatio(span.To, range.Min, range.Max));
                // The area changes sides where it crosses its base.
                if (run.Count > 0 && (run[run.Count - 1].High - run[run.Count - 1].Low) * (item.High - item.Low) < 0D) {
                    (double Category, double Low, double High) last = run[run.Count - 1];
                    double share = (last.High - last.Low) / (last.High - last.Low - item.High + item.Low), cross = last.Low + share * (item.Low - last.Low);
                    run.Add((last.Category + share * (item.Category - last.Category), cross, cross));
                }
                run.Add(item);
                if (item.High < 0D || item.High > 1D || !IsVisibleCategory(category, layout)) continue;
                int seriesIndex = s, pointIndex = category;
                labels.Add(() => AddOfficeAreaLabel(space.Drawing, snapshot, layout, style, categories[pointIndex], series[seriesIndex], color,
                    space.Project(space.At(item.Category, item.High, front)), space.Project(space.At(item.Category, Math.Max(0D, Math.Min(1D, item.Low)), front)).Y, seriesIndex, pointIndex));
            }
            foreach (List<(double Category, double Low, double High)> part in runs.Select(item => ClipToRatios(item, layout))) {
                if (part.Count < 2) continue;
                var pieces = new List<(double Farness, Action Draw)>();
                for (int index = 1; index < part.Count; index++) {
                    (double Category, double Low, double High) from = part[index - 1], to = part[index];
                    pieces.Add((space.Camera.GetFarness(0, (from.Category + to.Category) / 2D), () => {
                        double middle = (from.Category + to.Category) / 2D, level = (from.Low + from.High + to.Low + to.High) / 4D;
                        OfficeChartSpacePoint inside = space.At(middle, level, (near + far) / 2D);
                        if (Math.Abs(from.High - from.Low) + Math.Abs(to.High - to.Low) < 1E-9D) return;
                        space.Face(GetStrip(from.Category, from.High, to.Category, to.High), inside, color, look);
                        space.Face(GetStrip(from.Category, from.Low, to.Category, to.Low), inside, color, look);
                    }));
                }
                foreach ((_, Action draw) in pieces.OrderByDescending(item => item.Farness)) draw();
                foreach (int end in new[] { 0, part.Count - 1 }) {
                    if (Math.Abs(part[end].High - part[end].Low) < 1E-9D) continue;
                    space.Face(new[] { space.At(part[end].Category, part[end].Low, near), space.At(part[end].Category, part[end].High, near),
                            space.At(part[end].Category, part[end].High, far), space.At(part[end].Category, part[end].Low, far) },
                        space.At((part[0].Category + part[part.Count - 1].Category) / 2D, 0D, near), color, look);
                }
                OfficeChartSpacePoint[] outline = part.Select(item => space.At(item.Category, item.High, front))
                    .Concat(part.AsEnumerable().Reverse().Select(item => space.At(item.Category, item.Low, front))).ToArray();
                fronts.Add(() => space.Paint(outline, new OfficeChartSpacePoint(0D, 0D, space.BackWall > 0D ? -1D : 1D), color, look, front: true));

                OfficeChartSpacePoint[] GetStrip(double first, double firstValue, double second, double secondValue) => new[] {
                    space.At(first, firstValue, near), space.At(second, secondValue, near), space.At(second, secondValue, far), space.At(first, firstValue, far) };
            }
            if (space.Rows == 1) continue;
            // A nearer row covers the front of a farther one.
            DrawFronts();
            if (layout.PlotDetails?.AreaDropLines is { } own) AddThreeDDropLines(space, own, style, layout, range, front, GetTops(new[] { s }));
        }
        DrawFronts();
        if (space.Rows == 1 && layout.PlotDetails?.AreaDropLines is { } shared)
            AddThreeDDropLines(space, shared, style, layout, range, space.BackWall > 0D ? space.GetRow(0).Near : space.GetRow(0).Far, GetTops(order));

        // Where the areas of a row end, which share one drop line in each category.
        IEnumerable<(int Index, double Category, double Value)> GetTops(IReadOnlyList<int> rows) {
            for (int category = 0; category < categories.Count; category++) {
                double[] ends = rows.Select(row => values[row][category]).Where(span => span.HasValue).Select(span => GetSpaceRatio(span!.Value.To, range.Min, range.Max)).ToArray();
                if (ends.Length > 0) yield return (category, LimitRatio(GetThreeDCategory(space, snapshot, layout, category)), ends.Max());
            }
        }

        void DrawFronts() {
            foreach (Action draw in fronts) draw();
            fronts.Clear();
        }
    }
}
