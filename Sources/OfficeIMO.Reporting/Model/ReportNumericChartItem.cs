using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Plots pairs or bubble sizes calculated from an independent report chart group.</summary>
internal sealed class ReportNumericChartItem(ReportRectangle rectangle, ReportChartGrid grid, OfficeChartType chartType,
    string title, string categoryTitle, string valueTitle, string fontFamily)
    : ReportSeriesChartItem(rectangle, title, categoryTitle, valueTitle, fontFamily, chartType) {
    internal ReportChartGrid Grid => grid;
    internal const int SeriesRgb = 0x5a79a5;

    protected override (OfficeChartData Data, bool HasData) ReadData(ReportScope scope, CancellationToken token) {
        var points = scope.ChartPoints(Grid, token);
        scope.SpendWork(points.Count + 1L);
        bool hasData = points.Count > 0;
        var labels = hasData ? points.Select(point => point.Label) : [string.Empty];
        var x = points.Select(point => point.X);
        var y = points.Select(point => point.Y);
        // Empty numeric series retain the axes and title without inventing a point.
        var series = ChartType == OfficeChartType.Bubble
            ? OfficeSeries.CreateBubble(SeriesName, x, y, points.Select(point => point.Size.GetValueOrDefault()), showInLegend: false)
            : new OfficeSeries(SeriesName, y) {
                XValues = x.ToArray(),
                ShowMarkers = hasData,
                ShowInLegend = false,
                ConnectLine = false,
                MarkerSize = OfficeLength.Points(4),
                MarkerShape = OfficeChartMarkerShape.Circle
            };
        return (new OfficeChartData(labels, [series]), hasData);
    }

    protected override OfficeChartStyle ChartStyle => new OfficeChartStyle() {
        SeriesPalette = [OfficeColor.FromRgb(90, 121, 165)],
        FontFamily = FontFamily,
        TitleFontFamily = FontFamily,
        ShowBorder = false,
        ShowBackground = false
    };

    protected override OfficeChartLayout ChartLayout(bool hasData) =>
        new OfficeChartLayout() {
            AxisTextFontFamily = FontFamily,
            ShowLegend = false,
            ShowMarkers = hasData,
            CategoryAxisTitle = CategoryTitle,
            ValueAxisTitle = ValueTitle
        };
}
