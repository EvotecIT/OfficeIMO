namespace OfficeIMO.Reporting.Model;

internal sealed class ReportSubreportItem(ReportRectangle rectangle, ReportSubreportSite site) : ReportItem(rectangle) {
    internal ReportSubreportSite Site { get; } = site;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var band = scope.ChildBand(Site);
        if (band is null) yield break;
        if (Rectangle.Left + Rectangle.Width > availableWidth + 0.001 || band.Height > availableBandHeight + 0.001) {
            throw new ReportException("REPORT_SUBREPORT_OVERFLOW", Site.ObjectName,
                "The positioned child exceeds the available report band.");
        }
        var placed = new PlacedReportItem[band.Items.Count];
        for (int i = 0; i < placed.Length; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            var item = band.Items[i];
            scope.SpendWork(item is PlacedReportText text ? text.Value.Length + 1L : 1L);
            placed[i] = item with { Rectangle = item.Rectangle with { Left = Rectangle.Left + item.Rectangle.Left } };
        }
        yield return new ReportBand(band.Height, placed);
    }
}
