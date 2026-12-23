using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

internal abstract class ReportSeriesChartItem(ReportRectangle rectangle, string title, string categoryTitle,
    string valueTitle, string fontFamily, OfficeChartType chartType = OfficeChartType.ColumnClustered, string? seriesName = null)
    : ReportChartItem(rectangle, title, fontFamily) {
    internal string CategoryTitle => categoryTitle;
    internal string ValueTitle => valueTitle;
    internal OfficeChartType ChartType => chartType;
    internal string SeriesName => seriesName ?? ValueTitle;

    protected override OfficeDrawing Draw(ReportScope scope, CancellationToken cancellationToken) {
        var (data, hasData) = ReadData(scope, cancellationToken);
        var snapshot = new OfficeChartSnapshot(ChartType, data) {
            Name = Title,
            Title = Title,
            Width = OfficeLength.Points(Rectangle.Width),
            Height = OfficeLength.Points(Rectangle.Height),
            Style = ChartStyle,
            Layout = ChartLayout(hasData)
        };
        return OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions {
            ExpandToMinimumCanvas = false, Culture = scope.Culture
        });
    }

    protected (OfficeChartData Data, bool HasData) CategoryData(List<string> labels, List<double> values) {
        bool hasData = labels.Count > 0;
        // A missing point allows the drawing renderer to retain the titles when no data is selected.
        if (!hasData) {
            labels.Add(string.Empty);
            values.Add(double.NaN);
        }
        return (new OfficeChartData(labels, [CreateSeries(values, hasData)]), hasData);
    }

    protected abstract (OfficeChartData Data, bool HasData) ReadData(ReportScope scope, CancellationToken token);
    protected virtual OfficeSeries CreateSeries(IReadOnlyList<double> values, bool hasData) => new(SeriesName, values);
    protected abstract OfficeChartStyle ChartStyle { get; }
    protected abstract OfficeChartLayout ChartLayout(bool hasData);
}
