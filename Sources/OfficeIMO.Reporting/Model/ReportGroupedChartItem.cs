using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Plots an absolute summary from each selected group in its prepared display order.</summary>
internal sealed class ReportGroupedChartItem(ReportRectangle rectangle, string dataset, ReportRecordGroup group,
    ReportRecordSummary summary, string title, string categoryTitle, string valueTitle, string fontFamily, int? borderRgb,
    OfficeChartType chartType = OfficeChartType.ColumnClustered, string? seriesName = null, bool showLegend = false, bool showBackground = true)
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

    // A series points to a group summary. The chart shape determines how the result
    // is drawn, never the source field type or the aggregation to apply.
    internal static bool SupportsSummary(ReportRecordSummary summary, Type? type) {
        if (summary is not { InGroup: true, GroupLevel: 1, AsPercentageOfReport: false, Calculation: null }
            || summary.CurrencyAggregate || summary.SumCalculatedCurrency) return false;
        if (summary.SumIntegerAsNumber) return summary.Operation == ReportSummaryOperation.Sum && type == typeof(int);
        return summary.Operation switch {
            ReportSummaryOperation.Count => type == typeof(int) || type == typeof(string) || type == typeof(double),
            ReportSummaryOperation.DistinctCount => type == typeof(int),
            ReportSummaryOperation.Sum => type == typeof(decimal) || type == typeof(double),
            ReportSummaryOperation.Average or ReportSummaryOperation.SampleStandardDeviation
                or ReportSummaryOperation.Minimum or ReportSummaryOperation.Maximum => type == typeof(double),
            _ => false
        };
    }

    protected override (OfficeChartData Data, bool HasData) ReadData(ReportScope scope, CancellationToken token) {
        var groups = scope.RecordGroups(Dataset);
        scope.SpendWork(groups.Count + 1L);
        var labels = new List<string>(groups.Count);
        var values = new List<double>(groups.Count);
        foreach (var category in groups) {
            token.ThrowIfCancellationRequested();
            category.Summaries.TryGetValue(Summary.Index, out var value);
            // A summary without a result, such as the deviation of one value, has nothing to draw.
            if (value is DBNull) {
                if (IsShape) continue;
                labels.Add(category.Key);
                values.Add(double.NaN);
                scope.SpendWork(category.Key.Length);
                continue;
            }
            double amount = (Summary.Operation, value) switch {
                (ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount, int count) => count,
                (ReportSummaryOperation.Sum, decimal sum) => (double)sum,
                (ReportSummaryOperation.Sum or ReportSummaryOperation.Average or ReportSummaryOperation.SampleStandardDeviation
                    or ReportSummaryOperation.Minimum or ReportSummaryOperation.Maximum, double number) => number,
                _ => throw new ReportException("REPORT_SUMMARY_MISSING", Summary.Field,
                    "The chart requires an evaluated summary of the authored type for each group.")
            };
            if (double.IsNaN(amount) || double.IsInfinity(amount) || (IsShape && amount < 0)) {
                throw new ReportException("REPORT_CHART_VALUE", Summary.Field,
                    "A chart requires finite values and a share of the total cannot be negative.");
            }
            scope.SpendWork(category.Key.Length);
            labels.Add(category.Key);
            values.Add(amount);
        }
        return CategoryData(labels, values);
    }

    protected override OfficeChartStyle ChartStyle =>
        new OfficeChartStyle() {
            SeriesPalette = IsShape ? null : [Color(ColumnRgb)],
            FontFamily = FontFamily,
            BorderColor = OfficeChartValues.Or(BorderRgb is int border ? Color(border) : null, OfficeChartStyle.Default.BorderColor),
            TitleFontFamily = FontFamily,
            PlotAreaBackgroundColor = Color(PlotRgb),
            ChartBorderWidth = OfficeChartValues.Points(BorderRgb.HasValue ? 1 : null),
            ValueGridlineColor = OfficeColor.FromRgb(0, 0, 0),
            ShowCategoryGridlines = false,
            ShowValueGridlines = true,
            ShowBorder = BorderRgb.HasValue,
            ShowBackground = showBackground
        };

    protected override OfficeChartLayout ChartLayout(bool hasData) =>
        new OfficeChartLayout() {
            AxisTextFontFamily = FontFamily,
            ShowLegend = ShowLegend && hasData,
            ShowDataLabels = ChartType == OfficeChartType.Funnel && hasData,
            ShowDataLabelCategoryNames = ChartType == OfficeChartType.Funnel,
            DataLabelFontFamily = FontFamily,
            CategoryAxisTitle = CategoryTitle,
            ValueAxisTitle = ValueTitle
        };

    protected override OfficeSeries CreateSeries(IReadOnlyList<double> values, bool hasData) => SquareMarkerSize is double size
        ? new OfficeSeries(SeriesName, values) {
            ShowMarkers = hasData,
            MarkerSize = OfficeLength.Points(size),
            MarkerShape = OfficeChartMarkerShape.Square
        }
        : base.CreateSeries(values, hasData);

    private static OfficeColor Color(int rgb) => OfficeColor.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);
}
