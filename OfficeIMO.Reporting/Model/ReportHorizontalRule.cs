using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>A fixed horizontal rule inside a positioned report band.</summary>
internal sealed class ReportHorizontalRule : ReportItem {
    internal ReportHorizontalRule(ReportRectangle rectangle, double thickness, int strokeRgb = 0,
        OfficeStrokeDashStyle dashStyle = OfficeStrokeDashStyle.Solid) : base(rectangle) {
        Thickness = thickness;
        StrokeRgb = strokeRgb;
        DashStyle = dashStyle;
    }

    internal double Thickness { get; }
    internal int StrokeRgb { get; }
    internal OfficeStrokeDashStyle DashStyle { get; }
    internal bool CenteredOnBandTop { get; init; }

    internal bool FitsBandHeight(double remainingBandHeight) =>
        (Rectangle.Top + .001 >= Thickness / 2 || CenteredOnBandTop && Rectangle.Top == 0)
        && remainingBandHeight + .001 >= Thickness / 2;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(1);
        if (!FitsBandHeight(availableBandHeight) || Rectangle.Left + Rectangle.Width > availableWidth + .001) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Horizontal rule", "The rule exceeds its positioned band.");
        }
        yield return new ReportBand(0, new[] { new PlacedReportRule(Rectangle with { Top = 0 }, Thickness) {
            StrokeRgb = StrokeRgb,
            DashStyle = DashStyle,
            RepeatOnHorizontalPages = RepeatOnHorizontalPages
        } });
    }
}
