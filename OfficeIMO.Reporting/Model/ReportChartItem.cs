using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

internal abstract class ReportChartItem(ReportRectangle rectangle, string title, string categoryTitle,
    string valueTitle, string fontFamily, OfficeChartType chartType = OfficeChartType.Column, string? seriesName = null)
    : ReportItem(rectangle) {
    internal string Title => title;
    internal string CategoryTitle => categoryTitle;
    internal string ValueTitle => valueTitle;
    internal string FontFamily => fontFamily;
    internal OfficeChartType ChartType => chartType;
    internal string SeriesName => seriesName ?? ValueTitle;
    internal OfficeDiagnostic Diagnostic { get; } = new("REPORT_CHART_PRESENTATION_APPROXIMATION",
        OfficeDiagnosticSeverity.Warning,
        "The chart preserves the authored bounds and uses the selected category totals. Plotting converts values to double precision. " +
        "The shared renderer supplies portable fonts, chart styling, axes and label placement.",
        title, lossKind: OfficeConversionLossKind.Approximation);

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!(Rectangle.Width > 0) || !(Rectangle.Height > 0) || Rectangle.Left < 0 || Rectangle.Top < 0
            || Rectangle.Left + Rectangle.Width > availableWidth + .001 || Rectangle.Height > availableBandHeight + .001) {
            throw new ReportException("REPORT_CHART_BOUNDS", Title, "The chart exceeds the containing report area.");
        }

        const double scale = 2;
        long pixels = (long)Math.Ceiling(Rectangle.Width * scale) * (long)Math.Ceiling(Rectangle.Height * scale);
        scope.SpendWork(pixels);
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
        var drawing = OfficeChartDrawingRenderer.Render(snapshot, useMinimumCanvas: false);
        byte[] image = OfficeDrawingRasterRenderer.ToPng(drawing, new OfficeDrawingRasterRenderOptions {
            Scale = scale, CancellationToken = cancellationToken
        });
        yield return new ReportBand(Rectangle.Height, [new PlacedReportImage(Rectangle with { Top = 0 }, image)]);
    }

    protected abstract (List<string> Labels, List<double> Values) ReadPoints(ReportScope scope, CancellationToken token);
    protected virtual OfficeSeries CreateSeries(IReadOnlyList<double> values, bool hasData) => new(SeriesName, values);
    protected abstract OfficeChartStyle ChartStyle { get; }
    protected abstract OfficeChartLayout ChartLayout(bool hasData);
}
