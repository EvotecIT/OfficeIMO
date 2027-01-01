namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // More pieces than this would make a drawing that cannot be used, so larger surfaces are drawn from fewer points.
    private const int MaximumSurfaceCells = 10000;

    private static OfficeColor GetBandColor(OfficeChartSurface surface, int band, int count) {
        if (surface.Bands != null && surface.Bands.TryGetValue(band, out OfficeChartPointStyle? own) &&
            (surface.Wireframe ? own.OutlineColor ?? own.FillColor : own.FillColor) is OfficeColor color) return color;
        IReadOnlyList<OfficeColor>? colors = count >= 1 && count <= surface.AutomaticColors.Count ? surface.AutomaticColors[count - 1] : surface.AutomaticColors.LastOrDefault();
        return colors != null && colors.Count > 0 ? colors[band % colors.Count] : GetSeriesColor(band);
    }

    private static bool HidesBand(OfficeChartSurface surface, int band) => surface.Bands != null && surface.Bands.TryGetValue(band, out OfficeChartPointStyle? own) &&
        (surface.Wireframe ? own.ShowOutline == false : own.NoFill);

    /// <summary>Where the bands of a surface begin and end: at the steps of the value axis, and at its ends where those have no mark.</summary>
    private static IReadOnlyList<double> GetSurfaceLevels(ValueRange range, IReadOnlyList<double> ticks) {
        if (ticks.Count == 0) return ticks;
        double least = Math.Abs(range.Max - range.Min) * 1E-6D;
        var levels = new List<double>(ticks);
        if (ticks[0] - range.Min > least) levels.Insert(0, range.Min);
        if (range.Max - ticks[ticks.Count - 1] > least) levels.Add(range.Max);
        return levels;
    }

    /// <summary>The legend of a surface chart, which lists its bands.</summary>
    private static IReadOnlyList<OfficeSeries> GetSurfaceLegendEntries(OfficeChartLayout layout, OfficeChartSurface surface, IReadOnlyList<double> ticks) {
        // Beside the chart the highest band stands on top, as on the axis.
        bool beside = layout.LegendPosition is not OfficeChartLegendPosition.Top and not OfficeChartLegendPosition.Bottom;
        return Enumerable.Range(0, Math.Max(0, ticks.Count - 1)).Select(index => {
            int band = beside ? ticks.Count - 2 - index : index;
            OfficeColor color = GetBandColor(surface, band, ticks.Count - 1);
            return new OfficeSeries(Format(ticks[band]) + "-" + Format(ticks[band + 1]), Array.Empty<double>()) {
                Color = color,
                ShowInLegend = surface.HiddenLegendEntries?.Contains(band) != true,
                SeriesStyle = HidesBand(surface, band) ? new OfficeChartPointStyle(noFill: true, showOutline: false) : surface.Wireframe ? new OfficeChartPointStyle(noFill: true, outlineColor: color, outlineWidth: OfficeLength.Points(0.75D)) : null,
                ChartType = OfficeChartType.ColumnClustered
            };
        }).ToArray();

        string Format(double tick) => FormatAxisLabel(GetAxisSourceValue(tick, layout, horizontal: false), layout, false, layout.VerticalAxisNumberFormat, layout.VerticalAxisDisplayUnitDivisor);
    }

    private static void AddThreeDSurface(ThreeDSpace space, OfficeChartSnapshot snapshot, OfficeChartLayout layout, OfficeChartSurface surface, ValueRange range, IReadOnlyList<double> ticks) {
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        int columns = snapshot.Data.Categories.Count, rows = series.Count;
        if (columns < 2 || rows < 2) {
            ReportRenderApproximation(snapshot.Name, "A surface needs two series and two categories, so none is drawn.");
            return;
        }
        double[] levels = ticks.Select(tick => GetPlotRatio(tick, range.Min, range.Max)).ToArray();
        int step = 1;
        // The last point is always drawn, so a rest counts as a cell.
        while (Math.Ceiling((columns - 1D) / step) * Math.Ceiling((rows - 1D) / step) > MaximumSurfaceCells) step++;
        if (step > 1) ReportRenderApproximation(snapshot.Name, "A surface with very many points is drawn from every " + step.ToString(LabelCulture) + "th of them.");
        int[] across = Pick(columns), along = Pick(rows);
        var points = new OfficeChartSpacePoint[along.Length, across.Length];
        var values = new double[along.Length, across.Length];
        for (int row = 0; row < along.Length; row++) {
            int slot = space.View.SeriesAxis?.Reversed == true ? rows - 1 - along[row] : along[row];
            for (int column = 0; column < across.Length; column++) {
                double value = GetPlotRatio(GetSeriesValue(series[along[row]], across[column]), range.Min, range.Max);
                values[row, column] = value;
                points[row, column] = space.At(GetThreeDCategory(space, snapshot, layout, across[column]), value, space.Depth * slot / (rows - 1D));
            }
        }
        var cells = new List<(double Z, double X, int Row, int Column)>();
        for (int row = 1; row < along.Length; row++)
            for (int column = 1; column < across.Length; column++)
                cells.Add((space.Camera.GetFarness(2, (points[row, column].Z + points[row - 1, column].Z) / 2D),
                    space.Camera.GetFarness(0, (points[row, column].X + points[row, column - 1].X) / 2D), row, column));
        foreach ((_, _, int row, int column) in cells.OrderByDescending(cell => cell.Z).ThenByDescending(cell => cell.X)) {
            OfficeChartSpacePoint a = points[row - 1, column - 1], b = points[row - 1, column], c = points[row, column], d = points[row, column - 1];
            // A cell bends along the diagonal between its higher corners.
            bool rising = values[row - 1, column - 1] + values[row, column] >= values[row - 1, column] + values[row, column - 1];
            OfficeChartSpacePoint[][] triangles = rising ? new[] { new[] { a, b, c }, new[] { a, c, d } } : new[] { new[] { a, b, d }, new[] { b, c, d } };
            foreach (OfficeChartSpacePoint[] triangle in triangles.OrderByDescending(GetFarness)) AddTriangle(triangle);
            if (!surface.Wireframe) continue;
            AddEdge(a, b);
            AddEdge(a, d);
            if (row == along.Length - 1) AddEdge(d, c);
            if (column == across.Length - 1) AddEdge(b, c);
        }

        int[] Pick(int count) {
            List<int> picked = Enumerable.Range(0, count).Where(index => index % step == 0).ToList();
            if (picked[picked.Count - 1] != count - 1) picked.Add(count - 1);
            return picked.ToArray();
        }

        double GetFarness(OfficeChartSpacePoint[] triangle) {
            var middle = new OfficeChartSpacePoint(triangle.Average(point => point.X), space.Height / 2D, triangle.Average(point => point.Z));
            return middle.Dot(space.Camera.GetView(middle));
        }

        void AddTriangle(OfficeChartSpacePoint[] triangle) {
            OfficeChartSpacePoint normal = ThreeDSpace.GetNormal(triangle);
            if (normal.Y < 0D) normal = normal.Scale(-1D);
            if (!space.Camera.Faces(triangle[0], normal)) normal = normal.Scale(-1D);
            // Points beyond the axis end on it, and the flat top they make has the colour after the last band.
            if (!surface.Wireframe && triangle.All(point => point.Y >= levels[levels.Length - 1] * space.Height - 1E-9D)) {
                Fill(triangle, levels.Length - 1);
                return;
            }
            for (int band = 0; band + 1 < levels.Length; band++) {
                double low = levels[band] * space.Height, high = levels[band + 1] * space.Height;
                List<OfficeChartSpacePoint> part = Clip(Clip(triangle, low, above: true), high, above: false);
                // A level part belongs to the band above it.
                if (part.Count < 3 || part.All(point => point.Y >= high - 1E-9D) && band + 2 < levels.Length) continue;
                if (surface.Wireframe) {
                    if (band + 2 >= levels.Length || HidesBand(surface, band)) continue;
                    OfficeChartSpacePoint[] contour = part.Where(point => Math.Abs(point.Y - high) < 1E-9D).ToArray();
                    if (contour.Length == 2) space.Line(contour[0], contour[1], GetBandColor(surface, band, levels.Length - 1), 0.75D);
                    continue;
                }
                Fill(part, band);
            }

            void Fill(IEnumerable<OfficeChartSpacePoint> part, int band) {
                if (HidesBand(surface, band)) return;
                OfficeColor shaded = space.ShadeSurface(GetBandColor(surface, band, Math.Max(band + 1, levels.Length - 1)), normal);
                AddPolygonShape(space.Drawing, part.Select(space.Project).ToArray(), shaded, shaded.A == 255 ? shaded : null, 0.3D, strokeLineJoin: OfficeStrokeLineJoin.Round);
            }
        }

        void AddEdge(OfficeChartSpacePoint from, OfficeChartSpacePoint to) {
            if (from.Y > to.Y) (from, to) = (to, from);
            for (int band = 0; band + 1 < levels.Length; band++) {
                double low = levels[band] * space.Height, high = levels[band + 1] * space.Height;
                bool last = band + 2 == levels.Length;
                if (to.Y < low || from.Y > high || from.Y >= high && !last || HidesBand(surface, band)) continue;
                OfficeColor color = GetBandColor(surface, band, levels.Length - 1);
                if (to.Y - from.Y < 1E-9D) {
                    space.Line(from, to, color, 0.75D);
                    return;
                }
                space.Line(At(Math.Max(low, from.Y)), At(Math.Min(high, to.Y)), color, 0.75D);
            }

            OfficeChartSpacePoint At(double height) => Between(from, to, height);
        }

        static OfficeChartSpacePoint Between(OfficeChartSpacePoint from, OfficeChartSpacePoint to, double height) {
            double share = (height - from.Y) / (to.Y - from.Y);
            return new OfficeChartSpacePoint(from.X + share * (to.X - from.X), height, from.Z + share * (to.Z - from.Z));
        }

        static List<OfficeChartSpacePoint> Clip(IReadOnlyList<OfficeChartSpacePoint> polygon, double height, bool above) {
            var result = new List<OfficeChartSpacePoint>(polygon.Count + 1);
            for (int index = 0; index < polygon.Count; index++) {
                OfficeChartSpacePoint from = polygon[index], to = polygon[(index + 1) % polygon.Count];
                bool keepsFrom = above ? from.Y >= height : from.Y <= height, keepsTo = above ? to.Y >= height : to.Y <= height;
                if (keepsFrom) result.Add(from);
                if (keepsFrom != keepsTo && Math.Abs(from.Y - height) > 1E-12D && Math.Abs(to.Y - height) > 1E-12D) result.Add(Between(from, to, height));
            }
            return result;
        }
    }
}
