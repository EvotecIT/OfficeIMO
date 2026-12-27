using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint {
    /// <summary>Owns native snapshot projection for public, image, and PDF chart consumers.</summary>
    internal static class PowerPointChartSnapshotMapper {
        internal static OfficeChartSnapshot ToOfficeSnapshot(PowerPointChartSnapshot snapshot,
            double width, double height, OfficeChartStyle? style = null, OfficeChartLayout? layout = null) {
            var series = snapshot.Data.Series.Select(item => {
                // Keep explicit native colors even if they equal the default palette.
                // Caller styles replace only colors materialized for automatic series.
                bool useNativeColor = style == null || !item.HasAutomaticSeriesColor;
                OfficeColor? color = useNativeColor ? item.Color : null;
                return item.BubbleSizes != null
                ? OfficeSeries.CreateStoredBubble(item.Name, item.XValues!, item.Values,
                    item.BubbleSizes, color, item.PointColors,
                    showInLegend: item.ShowInLegend,
                    markerOutlineColor: useNativeColor ? item.StrokeColor ?? color : null,
                    markerOutlineWidth: item.StrokeWidth is double markerOutlineWidthPoints1232 ? global::OfficeIMO.OfficeLength.Points(markerOutlineWidthPoints1232) : (global::OfficeIMO.OfficeLength?)null,
                    showMarkerOutline: item.ShowStroke)
                : new OfficeSeries(item.Name, item.Values) {
                    XValues = item.XValues,
                    Color = color,
                    PointColors = item.PointColors,
                    ShowMarkers = item.SharedAppearance?.ShowMarkers ?? true,
                    ShowInLegend = item.ShowInLegend,
                    ConnectLine = item.SharedAppearance?.ConnectLine ?? true,
                    MarkerSize = item.SharedAppearance?.MarkerSize,
                    MarkerShape = item.SharedAppearance?.MarkerShape,
                    MarkerOutlineColor = useNativeColor ? item.SharedAppearance?.MarkerOutlineColor ?? item.StrokeColor ?? color : null,
                    MarkerOutlineWidth = item.SharedAppearance?.MarkerOutlineWidth,
                    StrokeWidth = item.StrokeWidth is double strokeWidthPoints1992 ? global::OfficeIMO.OfficeLength.Points(strokeWidthPoints1992) : (global::OfficeIMO.OfficeLength?)null,
                    StrokeDashStyle = item.SharedAppearance?.StrokeDashStyle,
                    ChartType = item.ChartKind.HasValue ? MapKind(item.ChartKind.Value) : null,
                    AxisGroup = item.AxisGroup
                };
            }).Select((series, index) =>
                (series with {
                    SeriesStyle = snapshot.Data.Series[index].SharedAppearance?.SeriesStyle,
                    PointStyles = snapshot.Data.Series[index].PointStyles,
                    UnpairedBubbleSizes = snapshot.Data.Series[index].SharedAppearance?.UnpairedBubbleSizes,
                    PointExplosions = snapshot.Data.Series[index].SharedAppearance?.PointExplosions,
                    Trendline = snapshot.Data.Series[index].SharedAppearance?.Trendline,
                    StoredPoints = snapshot.Data.Series[index].SharedAppearance?.StoredPoints
                })
                    .WithErrorBars(snapshot.Data.Series[index].SharedAppearance?.ErrorBars)
                    .WithLineDetails(snapshot.Data.Series[index].SharedAppearance?.LineDetails)).ToList();
            return new OfficeChartSnapshot(MapKind(snapshot.ChartKind), new OfficeChartData(snapshot.Data.Categories, series)) {
                Name = snapshot.Name,
                Title = snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(width),
                Height = global::OfficeIMO.OfficeLength.Points(height),
                Style = style ?? snapshot.Style,
                Layout = layout ?? snapshot.Layout,
                BubbleScalePercent = snapshot.BubbleScalePercent,
                BubbleSizeMode = snapshot.BubbleSizeMode,
                RadialLayout = snapshot.RadialLayout
            };
        }

        internal static OfficeChartType MapKind(PowerPointChartSnapshotKind kind) => kind switch {
            PowerPointChartSnapshotKind.ClusteredColumn => OfficeChartType.ColumnClustered,
            PowerPointChartSnapshotKind.StackedColumn => OfficeChartType.ColumnStacked,
            PowerPointChartSnapshotKind.StackedColumn100 => OfficeChartType.ColumnStacked100,
            PowerPointChartSnapshotKind.ClusteredBar => OfficeChartType.BarClustered,
            PowerPointChartSnapshotKind.StackedBar => OfficeChartType.BarStacked,
            PowerPointChartSnapshotKind.StackedBar100 => OfficeChartType.BarStacked100,
            PowerPointChartSnapshotKind.Line => OfficeChartType.Line,
            PowerPointChartSnapshotKind.StackedLine => OfficeChartType.LineStacked,
            PowerPointChartSnapshotKind.StackedLine100 => OfficeChartType.LineStacked100,
            PowerPointChartSnapshotKind.Area => OfficeChartType.Area,
            PowerPointChartSnapshotKind.StackedArea => OfficeChartType.AreaStacked,
            PowerPointChartSnapshotKind.StackedArea100 => OfficeChartType.AreaStacked100,
            PowerPointChartSnapshotKind.Scatter => OfficeChartType.Scatter,
            PowerPointChartSnapshotKind.Radar => OfficeChartType.Radar,
            PowerPointChartSnapshotKind.Pie => OfficeChartType.Pie,
            PowerPointChartSnapshotKind.Doughnut => OfficeChartType.Doughnut,
            PowerPointChartSnapshotKind.Bubble => OfficeChartType.Bubble,
            _ => throw new ArgumentOutOfRangeException(nameof(kind), kind, "Unsupported chart snapshot kind.")
        };
    }
}
