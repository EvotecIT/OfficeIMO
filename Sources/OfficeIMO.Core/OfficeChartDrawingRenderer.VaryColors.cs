namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Office's "Vary colors by point" applies only to a chart with one series. Each point without
    // its own colour takes the palette colour of its category, and the legend lists the categories.
    private static OfficeSeries? GetPointColoredSeries(OfficeChartSnapshot snapshot) {
        if (!snapshot.Layout.VaryColorsByPoint || snapshot.Data.Series.Count != 1) return null;
        OfficeSeries series = snapshot.Data.Series[0];
        OfficeChartType kind = series.ChartType ?? snapshot.ChartType;
        return IsPieChart(kind) || IsDoughnutChart(kind) || IsAreaChart(kind) ? null : series;
    }

    private static OfficeChartSnapshot ApplyVaryColorsByPoint(OfficeChartSnapshot snapshot) {
        OfficeSeries? series = GetPointColoredSeries(snapshot);
        if (series == null) return snapshot;
        var colors = new OfficeColor?[series.Values.Count];
        for (int i = 0; i < colors.Length; i++)
            colors[i] = series.PointColors != null && i < series.PointColors.Count && series.PointColors[i].HasValue
                ? series.PointColors[i]
                : KeepsBubbleFill(snapshot, series) ? series.Color : GetSeriesColor(snapshot.Style, i);
        return new OfficeChartSnapshot(snapshot.ChartType, new OfficeChartData(snapshot.Data.Categories, new[] { series.WithPointColors(colors) })) {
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

    private static bool KeepsBubbleFill(OfficeChartSnapshot snapshot, OfficeSeries series) =>
        snapshot.Layout.PlotDetails?.KeepsBubbleFill == true && series.Color.HasValue;

    // One legend entry per category, painted like that category's point.
    private static IReadOnlyList<OfficeSeries>? GetPointColoredLegendSeries(OfficeChartSnapshot snapshot) {
        bool listed = !snapshot.Layout.VaryColorsByPoint && snapshot.Layout.ListsPointsInLegend && snapshot.Data.Series.Count == 1;
        OfficeSeries? series = listed ? snapshot.Data.Series[0] : GetPointColoredSeries(snapshot);
        // Office lists the series itself before its trendline, also when the trendline is one that is not drawn.
        if (series == null || !listed && !snapshot.Layout.ListsPointsInLegend && IsOfficeChart(snapshot.Layout)) return null;
        var entries = new List<OfficeSeries>(snapshot.Data.Categories.Count);
        IReadOnlyCollection<int>? hidden = snapshot.Layout.HiddenCategoryLegendIndexes;
        for (int i = 0; i < snapshot.Data.Categories.Count && i < series.Values.Count; i++) {
            if (hidden?.Contains(i) == true) continue;
            OfficeColor color = GetPointStyle(series, i)?.FillColor ??
                GetPointColor(series.PointColors, i, listed ? series.Color ?? GetSeriesColor(snapshot.Style, 0) : KeepsBubbleFill(snapshot, series) ? series.Color!.Value : GetSeriesColor(snapshot.Style, i));
            entries.Add(new OfficeSeries(snapshot.Data.Categories[i], new[] { 0D }) {
                Color = color,
                SeriesStyle = listed ? GetPointStyle(series, i) : null,
                ShowMarkers = series.ShowMarkers,
                ShowInLegend = true,
                ConnectLine = series.ConnectLine,
                MarkerSize = series.MarkerSize,
                MarkerShape = series.MarkerShape,
                ChartType = series.ChartType ?? snapshot.ChartType
            });
        }
        return entries;
    }
}
