using System.Globalization;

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
        return new OfficeChartSnapshot(snapshot.ChartType, new OfficeChartData(snapshot.Data.Categories, new[] { VaryLine(snapshot, series.WithPointColors(colors)) })) {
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

    // In a chart read from a file the line without a stored format varies too.
    private static OfficeSeries VaryLine(OfficeChartSnapshot snapshot, OfficeSeries series) =>
        IsOfficeChart(snapshot.Layout) && series.LineDetails is { AutomaticWidth: not null } details
            ? series.WithLineDetails(details with { VariesByPoint = true }) : series;

    private static OfficeSeries WithPointMarker(OfficeSeries series, int index) =>
        series.LineDetails is { VariesByPoint: true, AutomaticMarker: true } && series.MarkerShape != OfficeChartMarkerShape.None
            ? series with { MarkerShape = OfficeChartAutomaticMarkers.Get((uint)index) } : series;

    /// <summary>Draws the pieces of a line that runs along the categories, each in the colour of the point where it ends. The line may
    /// have been smoothed or cut since the points were placed.</summary>
    private static void AddVaryingLine(OfficeSeries series, OfficeColor color, OfficePoint[] line, bool[] visible, IReadOnlyList<OfficePoint> points,
        IReadOnlyList<int> order, Action<OfficePoint[], bool[], OfficeColor> add) {
        int next = 1, start = 0;
        double direction = order.Count > 1 && points[order[order.Count - 1]].X < points[order[0]].X ? -1D : 1D;
        while (start < line.Length - 1) {
            next = Advance(start, next);
            int end = start + 1;
            while (end < line.Length - 1 && Advance(end, next) == next) end++;
            int length = end - start + 1;
            var pieces = new OfficePoint[length];
            var shown = new bool[length];
            Array.Copy(line, start, pieces, 0, length);
            Array.Copy(visible, start, shown, 0, length);
            add(pieces, shown,
                next < order.Count ? GetPointColor(series.PointColors, order[next], color) : color);
            start = end;
        }

        // The first point at or after the middle of a piece.
        int Advance(int piece, int from) {
            double middle = (line[piece].X + line[piece + 1].X) / 2D * direction;
            while (from < order.Count - 1 && points[order[from]].X * direction < middle) from++;
            return from;
        }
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
            bool office = IsOfficeChart(snapshot.Layout);
            // X values that are texts are listed as such.
            string name = office && series.XValues is { } values && i < values.Count && double.TryParse(snapshot.Data.Categories[i], NumberStyles.Float, CultureInfo.InvariantCulture, out _)
                ? FormatAxisValue(series.SourceXValue?.Invoke(values[i]) ?? values[i], snapshot.Layout, percentDefault: false, series.LineDetails?.XFormats?[i] ?? "General")
                : snapshot.Data.Categories[i];
            var entry = new OfficeSeries(name, new[] { 0D }) {
                Color = color,
                SeriesStyle = listed ? GetPointStyle(series, i) : office && series.LineDetails?.VariesByPoint != true && HasLineKey(series.ChartType ?? snapshot.ChartType) ? series.SeriesStyle : null,
                ShowMarkers = series.ShowMarkers,
                ShowInLegend = true,
                ConnectLine = series.ConnectLine,
                MarkerSize = series.MarkerSize,
                MarkerShape = series.MarkerShape,
                ChartType = series.ChartType ?? snapshot.ChartType
            };
            if (office) entry = WithPointMarker((entry with { StrokeWidth = series.StrokeWidth, StrokeDashStyle = series.StrokeDashStyle }).WithLineDetails(series.LineDetails), i);
            entries.Add(entry);
        }
        return entries;
    }
}
