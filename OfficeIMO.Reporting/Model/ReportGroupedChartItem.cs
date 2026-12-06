using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Plots an absolute summary from each selected group in its prepared display order.</summary>
internal sealed class ReportGroupedChartItem(ReportRectangle rectangle, string dataset, ReportRecordGroup group,
    ReportRecordSummary summary, string title, string categoryTitle, string valueTitle, string fontFamily, int borderRgb)
    : ReportColumnChartItem(rectangle, title, categoryTitle, valueTitle, fontFamily) {
    internal const int ColumnRgb = 0x5a79a5;
    internal const int PlotRgb = 0xeeeeee;

    internal string Dataset => dataset;
    internal ReportRecordGroup Group => group;
    internal ReportRecordSummary Summary => summary;
    internal int BorderRgb => borderRgb;

    protected override (List<string> Labels, List<double> Values) ReadPoints(ReportScope scope, CancellationToken token) {
        var groups = scope.RecordGroups(Dataset);
        scope.SpendWork(groups.Count + 1L);
        var labels = new List<string>(groups.Count);
        var values = new List<double>(groups.Count);
        foreach (var category in groups) {
            token.ThrowIfCancellationRequested();
            if (!category.Summaries.TryGetValue(Summary.Index, out var value) || value is not decimal amount) {
                throw new ReportException("REPORT_SUMMARY_MISSING", Summary.Field,
                    "The chart requires an evaluated Currency summary for each group.");
            }
            scope.SpendWork(category.Key.Length);
            labels.Add(category.Key);
            values.Add((double)amount);
        }
        return (labels, values);
    }

    protected override OfficeChartStyle ChartStyle =>
        new(palette: [Color(ColumnRgb)], fontFamily: FontFamily, titleFontFamily: FontFamily,
            borderColor: Color(BorderRgb), chartBorderWidth: 1, plotAreaBackgroundColor: Color(PlotRgb),
            valueGridLineColor: OfficeColor.FromRgb(0, 0, 0), showCategoryGridLines: false, showValueGridLines: true);

    protected override OfficeChartLayout ChartLayout(bool hasData) =>
        new(categoryAxisTitle: CategoryTitle, valueAxisTitle: ValueTitle, axisTextFontFamily: FontFamily, showLegend: false);

    private static OfficeColor Color(int rgb) => OfficeColor.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);
}
