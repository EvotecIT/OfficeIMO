using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Plots an absolute summary from each selected group in its prepared display order.</summary>
internal sealed class ReportGroupedChartItem(ReportRectangle rectangle, string dataset, ReportRecordGroup group,
    ReportRecordSummary summary, string title, string categoryTitle, string valueTitle, string fontFamily, int? borderRgb,
    OfficeChartType chartType = OfficeChartType.Column, string? seriesName = null, bool showLegend = false, bool showBackground = true)
    : ReportSeriesChartItem(rectangle, title, categoryTitle, valueTitle, fontFamily, chartType, seriesName) {
    internal const int ColumnRgb = 0x5a79a5;
    internal const int PlotRgb = 0xeeeeee;

    internal string Dataset => dataset;
    internal ReportRecordGroup Group => group;
    internal ReportRecordSummary Summary => summary;
    internal int? BorderRgb => borderRgb;
    internal bool ShowLegend => showLegend;
    internal bool IsShape => ChartType is OfficeChartType.Funnel or OfficeChartType.Pie or OfficeChartType.Doughnut;
    internal double? SquareMarkerSize => ChartType is OfficeChartType.Line or OfficeChartType.Area ? 4 : null;

    protected override (OfficeChartData Data, bool HasData) ReadData(ReportScope scope, CancellationToken token) {
        var groups = scope.RecordGroups(Dataset);
        scope.SpendWork(groups.Count + 1L);
        var labels = new List<string>(groups.Count);
        var values = new List<double>(groups.Count);
        foreach (var category in groups) {
            token.ThrowIfCancellationRequested();
            category.Summaries.TryGetValue(Summary.Index, out var value);
            double amount = (ChartType, value) switch {
                (OfficeChartType.Column, decimal sum) => (double)sum,
                (OfficeChartType.Line or OfficeChartType.Funnel or OfficeChartType.Pie or OfficeChartType.Doughnut, int count) => count,
                (OfficeChartType.Area, double sum) => sum,
                _ => throw new ReportException("REPORT_SUMMARY_MISSING", Summary.Field,
                    "The chart requires an evaluated summary of the authored type for each group.")
            };
            scope.SpendWork(category.Key.Length);
            labels.Add(category.Key);
            values.Add(amount);
        }
        return CategoryData(labels, values);
    }

    protected override OfficeChartStyle ChartStyle =>
        new(palette: IsShape ? null : [Color(ColumnRgb)], fontFamily: FontFamily, titleFontFamily: FontFamily,
            borderColor: BorderRgb is int border ? Color(border) : null, chartBorderWidth: BorderRgb.HasValue ? 1 : null,
            showBackground: showBackground, showBorder: BorderRgb.HasValue, plotAreaBackgroundColor: Color(PlotRgb),
            valueGridLineColor: OfficeColor.FromRgb(0, 0, 0), showCategoryGridLines: false, showValueGridLines: true);

    protected override OfficeChartLayout ChartLayout(bool hasData) =>
        new(categoryAxisTitle: CategoryTitle, valueAxisTitle: ValueTitle, axisTextFontFamily: FontFamily,
            showLegend: ShowLegend && hasData, showDataLabels: ChartType == OfficeChartType.Funnel && hasData,
            showDataLabelCategoryNames: ChartType == OfficeChartType.Funnel, dataLabelFontFamily: FontFamily);

    protected override OfficeSeries CreateSeries(IReadOnlyList<double> values, bool hasData) => SquareMarkerSize is double size
        ? new OfficeSeries(SeriesName, values, xValues: null, color: null, pointColors: null, showMarkers: hasData,
            markerSize: OfficeLength.Points(size), markerShape: OfficeChartMarkerShape.Square)
        : base.CreateSeries(values, hasData);

    private static OfficeColor Color(int rgb) => OfficeColor.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);
}
