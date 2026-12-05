using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Plots a column total for each category from the same evaluated matrix used by the report.</summary>
internal sealed class ReportCrossTabChartItem(ReportRectangle rectangle, ReportCrossTab crossTab,
    string title, string categoryTitle, string valueTitle, string fontFamily) : ReportItem(rectangle) {
    internal ReportCrossTab CrossTab { get; } = crossTab;
    internal string Title => title;
    internal string CategoryTitle => categoryTitle;
    internal string ValueTitle => valueTitle;
    internal string FontFamily => fontFamily;
    internal OfficeDiagnostic Diagnostic { get; } = new("REPORT_CHART_PRESENTATION_APPROXIMATION",
        OfficeDiagnosticSeverity.Warning,
        "The chart preserves the authored bounds and uses the selected category totals. Plotting converts values to double precision. " +
        "The shared renderer supplies chart styling, axes and label placement.",
        title, lossKind: OfficeConversionLossKind.Approximation);

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!(Rectangle.Width > 0) || !(Rectangle.Height > 0) || Rectangle.Left + Rectangle.Width > availableWidth + .001
            || Rectangle.Height > availableBandHeight + .001) {
            throw new ReportException("REPORT_CHART_BOUNDS", title, "The chart exceeds the containing report area.");
        }

        var matrix = scope.CrossTab(CrossTab, cancellationToken);
        scope.SpendWork(matrix.Columns.Count + 1L);
        var labels = new List<string>(matrix.Columns.Count);
        var values = new List<double>(matrix.Columns.Count);
        for (int i = 0; i < matrix.Columns.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            string label = Convert.ToString(matrix.Columns[i].Value, scope.Culture) ?? string.Empty;
            scope.SpendWork(label.Length);
            labels.Add(label);
            values.Add(Convert.ToDouble(matrix.Value(matrix.Rows.Count, i), scope.Culture));
        }

        const double scale = 2;
        long pixels = (long)Math.Ceiling(Rectangle.Width * scale) * (long)Math.Ceiling(Rectangle.Height * scale);
        scope.SpendWork(pixels);
        // Core expects at least one category. A single missing point retains the titles for an empty dataset.
        if (labels.Count == 0) {
            labels.Add(string.Empty);
            values.Add(double.NaN);
        }
        var layout = new OfficeChartLayout(categoryAxisTitle: categoryTitle, valueAxisTitle: valueTitle,
            axisTextFontFamily: fontFamily, legendFontFamily: fontFamily,
            showLegend: matrix.Columns.Count > 0).WithVaryColorsByPoint(true);
        var style = new OfficeChartStyle(fontFamily: fontFamily, titleFontFamily: fontFamily, showBorder: false);
        var snapshot = new OfficeChartSnapshot(title, title, OfficeChartType.Column,
            new OfficeChartData(labels, [new OfficeSeries(valueTitle, values)]),
            OfficeLength.Points(Rectangle.Width), OfficeLength.Points(Rectangle.Height), style, layout);
        var drawing = OfficeChartDrawingRenderer.Render(snapshot, useMinimumCanvas: false);
        byte[] image = OfficeDrawingRasterRenderer.ToPng(drawing, new OfficeDrawingRasterRenderOptions {
            Scale = scale, CancellationToken = cancellationToken
        });
        yield return new ReportBand(Rectangle.Height, [new PlacedReportImage(Rectangle with { Top = 0 }, image)]);
    }
}
