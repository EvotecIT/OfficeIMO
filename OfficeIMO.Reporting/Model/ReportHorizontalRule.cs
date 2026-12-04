namespace OfficeIMO.Reporting.Model;

/// <summary>A fixed horizontal rule inside a positioned report band.</summary>
internal sealed class ReportHorizontalRule : ReportItem {
    internal ReportHorizontalRule(ReportRectangle rectangle, double thickness) : base(rectangle) => _thickness = thickness;

    private readonly double _thickness;
    internal double Thickness => _thickness;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(1);
        if (Rectangle.Top < _thickness / 2 || _thickness / 2 > availableBandHeight ||
            Rectangle.Left + Rectangle.Width > availableWidth + .001) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Horizontal rule", "The rule exceeds its positioned band.");
        }
        yield return new ReportBand(0, new[] { new PlacedReportRule(Rectangle with { Top = 0 }, _thickness) {
            RepeatOnHorizontalPages = RepeatOnHorizontalPages
        } });
    }
}
