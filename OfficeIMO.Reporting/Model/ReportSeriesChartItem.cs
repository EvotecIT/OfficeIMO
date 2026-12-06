using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

internal abstract class ReportSeriesChartItem(ReportRectangle rectangle, string title, string categoryTitle,
    string valueTitle, string fontFamily, OfficeChartType chartType = OfficeChartType.Column, string? seriesName = null)
    : ReportChartItem(rectangle, title, fontFamily) {
    internal string CategoryTitle => categoryTitle;
    internal string ValueTitle => valueTitle;
    internal OfficeChartType ChartType => chartType;
    internal string SeriesName => seriesName ?? ValueTitle;

    protected override OfficeDrawing Draw(ReportScope scope, CancellationToken cancellationToken) {
        var (labels, values) = ReadPoints(scope, cancellationToken);
        bool hasData = labels.Count > 0;
        // A missing point allows the drawing renderer to retain the titles when no data is selected.
        if (!hasData) {
            labels.Add(string.Empty);
            values.Add(double.NaN);
        }
        var snapshot = new OfficeChartSnapshot(Title, Title, ChartType,
            new OfficeChartData(labels, [CreateSeries(values, hasData)]),
            OfficeLength.Points(Rectangle.Width), OfficeLength.Points(Rectangle.Height), ChartStyle, ChartLayout(hasData));
        return OfficeChartDrawingRenderer.Render(snapshot, useMinimumCanvas: false);
    }

    protected abstract (List<string> Labels, List<double> Values) ReadPoints(ReportScope scope, CancellationToken token);
    protected virtual OfficeSeries CreateSeries(IReadOnlyList<double> values, bool hasData) => new(SeriesName, values);
    protected abstract OfficeChartStyle ChartStyle { get; }
    protected abstract OfficeChartLayout ChartLayout(bool hasData);
}
