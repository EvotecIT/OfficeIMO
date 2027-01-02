namespace OfficeIMO.Reporting.Model;

internal sealed class ReportSubreportItem(ReportRectangle rectangle, ReportSubreportSite site) : ReportItem(rectangle) {
    private const double RuleThickness = 0.5;

    internal ReportSubreportSite Site { get; } = site;
    internal bool ExpandedFromOnDemand { get; init; }
    internal int? TopRuleRgb { get; init; }
    internal int? BottomRuleRgb { get; init; }
    internal ReportBoxStroke? Frame { get; init; }
    internal bool CanContinue => Site.Band is ReportBandKind.Detail or ReportBandKind.ReportFooter
        && TopRuleRgb is null && BottomRuleRgb is null && Frame is null;

    // A transparent header placement paints only the visible child content within the parent page.
    internal double PrintableWidth(double parentWidth) => Site.Band == ReportBandKind.ReportHeader && TopRuleRgb is null && BottomRuleRgb is null && Frame is null
        ? Math.Min(Rectangle.Width, parentWidth - Rectangle.Left) : Rectangle.Width;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) => Measure(scope, availableWidth, availableBandHeight, cancellationToken, allowContinuation: false);

    internal IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken, bool allowContinuation) {
        cancellationToken.ThrowIfCancellationRequested();
        var band = scope.ChildBand(Site);
        if (band is null) yield break;
        int ruleCount = (TopRuleRgb.HasValue ? 1 : 0) + (BottomRuleRgb.HasValue ? 1 : 0);
        var continuation = allowContinuation && Rectangle.Height <= availableBandHeight + .001 ? band.Continuation : null;
        double width = PrintableWidth(availableWidth);
        if (width <= 0 || Rectangle.Left + width > availableWidth + 0.001 || (continuation is null && band.Height > availableBandHeight + 0.001)
            || band.Height < RuleThickness * ruleCount || Frame is { } stroke && stroke.Thickness >= Math.Min(width, band.Height)) {
            throw new ReportException("REPORT_SUBREPORT_OVERFLOW", Site.ObjectName,
                "The positioned child exceeds the available report band.");
        }
        int frameCount = Frame.HasValue ? 1 : 0;
        var placed = new PlacedReportItem[band.Items.Count + ruleCount + frameCount];
        if (Frame is { } frame) {
            placed[0] = new PlacedReportFilledBox(new ReportRectangle(Rectangle.Left, 0, width, band.Height), null, 0) { Stroke = frame };
        }
        for (int i = 0; i < band.Items.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            var item = band.Items[i];
            scope.SpendWork(item.PlacementWork);
            placed[i + frameCount] = item with { Rectangle = item.Rectangle with { Left = Rectangle.Left + item.Rectangle.Left } };
        }
        scope.SpendWork(ruleCount + frameCount);
        if (TopRuleRgb is int topRgb) placed[band.Items.Count + frameCount] = PlaceRule(RuleThickness / 2, topRgb);
        if (BottomRuleRgb is int bottomRgb) placed[placed.Length - 1] = PlaceRule(band.Height - RuleThickness / 2, bottomRgb);
        yield return new ReportBand(band.Height, placed) { Continuation = continuation };
    }

    private PlacedReportRule PlaceRule(double top, int color) =>
        new(new ReportRectangle(Rectangle.Left, top, Rectangle.Width, 0), RuleThickness) { StrokeRgb = color };
}
