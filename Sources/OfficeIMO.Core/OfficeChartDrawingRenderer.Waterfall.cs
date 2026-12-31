namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private static readonly string[] WaterfallLegendNames = { "Increase", "Decrease", "Total" };

    /// <summary>
    /// Turns the changes of a waterfall chart into columns that start where the one before ended. A total starts at zero,
    /// and the next change goes on from it. The columns are stacked ones with starts of their own, so axes, labels and
    /// connector lines need no special cases.
    /// </summary>
    private static OfficeChartSnapshot ApplyWaterfall(OfficeChartSnapshot snapshot) {
        OfficeChartWaterfall? stored = snapshot.Layout.PlotDetails?.Waterfall;
        if (snapshot.ChartType != OfficeChartType.Waterfall && stored == null) return snapshot;
        OfficeChartWaterfall waterfall = stored ?? new OfficeChartWaterfall(Styles: snapshot.Data.Series.SelectMany(series => Enumerable.Range(0, 3).Select(kind =>
            // The colour or style of a series applies to all its columns.
            OfficeChartPointStyle.Inherit(series.SeriesStyle, new OfficeChartPointStyle(series.Color ?? GetSeriesColor(snapshot.Style, kind)))!)).ToArray());
        // A missing value changes nothing, and the kind of a column decides its colour.
        OfficeChartLayout layout = snapshot.Layout with { BlankDisplay = OfficeChartBlankDisplay.Gap, VaryColorsByPoint = false };
        if (HasScale(layout, horizontal: false)) {
            ReportRenderApproximation(snapshot.Name, "The value axis of a waterfall chart is drawn linear and from the bottom to the top.");
            layout = layout with { VerticalAxisLogBase = null, ReverseVerticalValueAxis = false };
        }
        if (stored == null) {
            layout = WithWaterfall(layout, waterfall, new OfficeChartPointStyle());
        }
        if (snapshot.Data.Series.Any(series => series.Totals != null)) {
            // Totals given with a series count more than the stored ones, for its columns and its connector lines.
            waterfall = waterfall with {
                Totals = snapshot.Data.Series.Select((series, index) => series.Totals != null ? new HashSet<int>(series.Totals)
                    : waterfall.Totals is { } known && index < known.Count ? known[index] : Array.Empty<int>()).ToArray()
            };
            layout = layout with { PlotDetails = layout.PlotDetails! with { Waterfall = waterfall } };
        }
        var series = new List<OfficeSeries>(snapshot.Data.Series.Count);
        for (int index = 0; index < snapshot.Data.Series.Count; index++) {
            OfficeSeries current = snapshot.Data.Series[index];
            var starts = new double[current.Values.Count];
            var styles = new OfficeChartPointStyle?[starts.Length];
            double level = 0D;
            for (int point = 0; point < starts.Length; point++) {
                double value = current.Values[point];
                bool total = waterfall.IsTotal(index, point);
                starts[point] = total ? 0D : level;
                // An empty cell changes nothing. Sums that no axis can show stay finite.
                if (!double.IsNaN(value) && !double.IsInfinity(value)) level = Math.Max(-1E300D, Math.Min(1E300D, starts[point] + value));
                OfficeChartPointStyle look = GetWaterfallStyle(waterfall, snapshot.Style, index, total ? 2 : value < 0D ? 1 : 0);
                // The notes of a restated chart hold no shadows and bevels.
                if (current.SeriesStyle?.Effects is { } effects) look = OfficeChartPointStyle.Inherit(new OfficeChartPointStyle().WithEffects(effects), look)!;
                styles[point] = OfficeChartPointStyle.Inherit(stored == null ? GetPointStyle(current, point) : GetPointStyle(current.PointStyles, point), look);
            }
            series.Add(current.WithStackedSteps(current.Values, starts, current.Values, OfficeChartType.ColumnStacked) with { SeriesStyle = null, PointStyles = styles });
        }
        layout = layout with { PlotDetails = layout.PlotDetails! with { NameHeight = snapshot.Height.ToPoints() } };
        return new OfficeChartSnapshot(OfficeChartType.ColumnStacked, new OfficeChartData(snapshot.Data.Categories, series)) {
            Name = snapshot.Name, Title = snapshot.Title, Width = snapshot.Width, Height = snapshot.Height, Style = snapshot.Style, Layout = layout
        };
    }

    private static OfficeChartLayout WithWaterfall(OfficeChartLayout layout, OfficeChartWaterfall waterfall, OfficeChartPointStyle? lines) => layout with {
        BarOverlapPercent = 100,
        DataLabelPosition = layout.DataLabelPosition == OfficeChartDataLabelPosition.BestFit ? OfficeChartDataLabelPosition.OutsideEnd : layout.DataLabelPosition,
        PlotDetails = (layout.PlotDetails ?? new OfficeChartPlotDetails()) with { Waterfall = waterfall, SeriesLines = lines }
    };

    // The totals say what the values mean, so they stay when a caller replaces the layout.
    private static OfficeChartLayout KeepWaterfall(OfficeChartLayout stored, OfficeChartLayout replacement) =>
        stored.PlotDetails is { Waterfall: { } waterfall } details && replacement.PlotDetails?.Waterfall == null
            ? WithWaterfall(replacement, waterfall, details.SeriesLines) : replacement;

    // The axis of a waterfall always holds zero, where its first column starts.
    private static bool MayLeaveOutZero(OfficeChartLayout layout) => IsOfficeChart(layout) && layout.PlotDetails?.Waterfall == null;

    private static OfficeChartPointStyle GetWaterfallStyle(OfficeChartWaterfall waterfall, OfficeChartStyle style, int series, int kind) =>
        waterfall.Styles is { } styles && series * 3 + kind < styles.Count ? styles[series * 3 + kind] : new OfficeChartPointStyle(GetSeriesColor(style, kind));

    /// <summary>The legend of a waterfall chart names the kinds of its columns, also those it does not have.</summary>
    private static IReadOnlyList<OfficeSeries>? GetWaterfallLegend(OfficeChartSnapshot snapshot) =>
        snapshot.Layout.PlotDetails?.Waterfall is not { } waterfall ? null : WaterfallLegendNames.Select((name, kind) => {
            OfficeChartPointStyle style = GetWaterfallStyle(waterfall, snapshot.Style, 0, kind);
            return new OfficeSeries(name, new[] { 0D }) {
                Color = style.FillColor, SeriesStyle = style, ShowInLegend = true, ChartType = OfficeChartType.ColumnClustered
            };
        }).ToList();
}
