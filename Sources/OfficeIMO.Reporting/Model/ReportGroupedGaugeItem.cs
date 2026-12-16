using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Plots the prepared count and average target for each selected report group.</summary>
internal sealed class ReportGroupedGaugeItem(ReportRectangle rectangle, string dataset, ReportRecordGroup group,
    ReportRecordSummary count, ReportRecordSummary target, string title, string fontFamily)
    : ReportChartItem(rectangle, title, fontFamily) {
    internal string Dataset => dataset;
    internal ReportRecordGroup Group => group;
    internal ReportRecordSummary Count => count;
    internal ReportRecordSummary Target => target;

    protected override OfficeDrawing Draw(ReportScope scope, CancellationToken cancellationToken) {
        var groups = scope.RecordGroups(Dataset);
        scope.SpendWork(groups.Count * 32L + 1);
        var readings = new OfficeGaugeReading[groups.Count];
        for (int i = 0; i < groups.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            var category = groups[i];
            scope.SpendWork(category.Key.Length);
            if (!category.Summaries.TryGetValue(Count.Index, out object? value) || value is not int orders
                || !category.Summaries.TryGetValue(Target.Index, out object? average)
                || average is not (double or DBNull)) {
                throw new ReportException("REPORT_SUMMARY_MISSING", Title,
                    "The gauge requires the evaluated count and average target for each group.");
            }
            readings[i] = new OfficeGaugeReading(category.Key, orders, average is double number ? number : null);
        }
        var style = new OfficeChartStyle() { FontFamily = FontFamily, ShowBorder = false, ShowBackground = false };
        return OfficeChartDrawingRenderer.RenderGauge(Title, Rectangle.Width, Rectangle.Height, readings,
            style, scope.Culture, cancellationToken);
    }
}
