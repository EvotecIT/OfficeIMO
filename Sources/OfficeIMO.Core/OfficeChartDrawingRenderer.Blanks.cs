namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Office draws an empty cell in an area series at zero, except for an unstacked area of a chart that
    // leaves gaps, which ends at the cell and starts again after it. It draws it at zero in line, scatter, radar and bar series only when asked to.
    private static OfficeChartSnapshot ApplyBlankDisplay(OfficeChartSnapshot snapshot) {
        bool zeroRequested = snapshot.Layout.BlankDisplay == OfficeChartBlankDisplay.Zero;
        OfficeSeries[]? replaced = null;
        IReadOnlyList<OfficeSeries> series = snapshot.Data.Series;
        for (int s = 0; s < series.Count; s++) {
            OfficeSeries current = series[s];
            OfficeChartType kind = current.ChartType ?? snapshot.ChartType;
            bool zero = IsAreaChart(kind) && !LeavesAreaGap(snapshot, kind) || zeroRequested && !IsPieChart(kind) && !IsDoughnutChart(kind) &&
                kind != OfficeChartType.Bubble && current.BubbleSizes == null;
            // Office draws nothing past the end of a series that is shorter than the axis. Only stacks need a value there.
            int end = current.StoredPoints is int stored && !IsStackedAreaChart(kind) && !IsPercentStackedAreaChart(kind) ? stored : current.Values.Count;
            if (!zero || !HasMissingValue(current.Values, end)) continue;
            var values = new double[current.Values.Count];
            for (int i = 0; i < values.Length; i++) values[i] = i >= end || IsFiniteChartValue(current.Values[i]) ? current.Values[i] : 0D;
            replaced ??= series.ToArray();
            replaced[s] = current.WithValues(values);
        }

        return replaced == null ? snapshot : new OfficeChartSnapshot(snapshot.ChartType, new OfficeChartData(snapshot.Data.Categories, replaced)) {
            Name = snapshot.Name,
            Title = snapshot.Title,
            Width = snapshot.Width,
            Height = snapshot.Height,
            Style = snapshot.Style,
            Layout = snapshot.Layout,
            BubbleScalePercent = snapshot.BubbleScalePercent,
            BubbleSizeMode = snapshot.BubbleSizeMode,
            RadialLayout = snapshot.RadialLayout
        };
    }

    private static bool LeavesAreaGap(OfficeChartSnapshot snapshot, OfficeChartType kind) => kind == OfficeChartType.Area &&
        snapshot.Layout is { BlankDisplay: OfficeChartBlankDisplay.Gap, PlotDetails.OfficeAxisSteps: true };

    // An empty cell in an area series is drawn at zero but has no value, so it gets no data label.
    // Under OOXML dispBlanksAs="zero" the cell is a real zero and keeps its label.
    private static HashSet<(int Series, int Point)>? GetMissingAreaPoints(OfficeChartSnapshot snapshot) {
        if (snapshot.Layout.BlankDisplay == OfficeChartBlankDisplay.Zero || !snapshot.Layout.ShowDataLabels) return null;
        HashSet<(int Series, int Point)>? missing = null;
        for (int s = 0; s < snapshot.Data.Series.Count; s++) {
            OfficeSeries series = snapshot.Data.Series[s];
            if (!IsAreaChart(series.ChartType ?? snapshot.ChartType)) continue;
            for (int i = 0; i < series.Values.Count; i++)
                if (!IsFiniteChartValue(series.Values[i])) (missing ??= new HashSet<(int Series, int Point)>()).Add((s, i));
        }
        return missing;
    }

    private static bool HasMissingValue(IReadOnlyList<double> values, int end) {
        for (int i = 0; i < end; i++) if (!IsFiniteChartValue(values[i])) return true;
        return false;
    }

    // Spanning a missing value joins the points on either side of it directly, so only plotted points remain.
    private static void CompactPlottedPoints(IReadOnlyList<OfficePoint> points, IReadOnlyList<bool> plotted,
        out OfficePoint[] compactPoints, out bool[] compactPlotted) {
        var kept = new List<OfficePoint>(points.Count);
        for (int i = 0; i < points.Count; i++) if (plotted[i]) kept.Add(points[i]);
        compactPoints = kept.ToArray();
        compactPlotted = Enumerable.Repeat(true, compactPoints.Length).ToArray();
    }
}
