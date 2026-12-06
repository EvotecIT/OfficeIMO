using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

internal abstract class ReportChartItem(ReportRectangle rectangle, string title, string fontFamily) : ReportItem(rectangle) {
    internal string Title => title;
    internal string FontFamily => fontFamily;
    internal OfficeDiagnostic Diagnostic { get; } = new("REPORT_CHART_PRESENTATION_APPROXIMATION",
        OfficeDiagnosticSeverity.Warning,
        "The chart preserves the authored bounds and uses the evaluated summaries. Plotting converts values to double precision. " +
        "The shared renderer supplies portable fonts, chart styling, scales and label placement.",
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
        var drawing = Draw(scope, cancellationToken);
        byte[] image = OfficeDrawingRasterRenderer.ToPng(drawing, new OfficeDrawingRasterRenderOptions {
            Scale = scale, CancellationToken = cancellationToken
        });
        yield return new ReportBand(Rectangle.Height, [new PlacedReportImage(Rectangle with { Top = 0 }, image)]);
    }

    protected abstract OfficeDrawing Draw(ReportScope scope, CancellationToken cancellationToken);
}
