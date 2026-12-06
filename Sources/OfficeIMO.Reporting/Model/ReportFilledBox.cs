namespace OfficeIMO.Reporting.Model;

internal readonly record struct ReportBoxStroke(int Rgb, double Thickness);

/// <summary>A box with optional fill positioned within one report band.</summary>
internal sealed class ReportFilledBox(ReportRectangle rectangle, int? fillRgb, double cornerRadius) : ReportItem(rectangle) {
    internal int? FillRgb { get; } = fillRgb;
    internal double CornerRadius { get; } = cornerRadius;
    internal ReportBoxStroke? Stroke { get; init; }

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        scope.SpendWork(1);
        if (Rectangle.Left + Rectangle.Width > availableWidth + .001 || Rectangle.Height > availableBandHeight + .001) {
            throw new ReportException("REPORT_BAND_OVERFLOW", "Filled box", "The box exceeds its positioned band.");
        }
        yield return new ReportBand(Rectangle.Height,
            [new PlacedReportFilledBox(Rectangle with { Top = 0 }, FillRgb, CornerRadius) {
                RepeatOnHorizontalPages = RepeatOnHorizontalPages,
                Stroke = Stroke
            }]);
    }
}

internal sealed record PlacedReportFilledBox(ReportRectangle Rectangle, int? FillRgb, double CornerRadius) : PlacedReportItem(Rectangle) {
    internal ReportBoxStroke? Stroke { get; init; }
    internal bool IsSectionBackground { get; init; }
    internal bool IsInlineSectionBackground { get; init; }
}
