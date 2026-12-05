namespace OfficeIMO.Reporting.Model;

/// <summary>Measures the authored detail sections in order for each evaluated record.</summary>
internal sealed class ReportPositionedDetails(string dataset, IReadOnlyList<ReportPositionedBandItem> bands)
    : ReportItem(new ReportRectangle(0, 0, 0, bands.Sum(band => band.Rectangle.Height))) {
    internal string Dataset { get; } = dataset;
    internal IReadOnlyList<ReportPositionedBandItem> Bands { get; } = bands;

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth, double availableBandHeight,
        CancellationToken cancellationToken) {
        if (Bands.Count == 0) yield break;
        foreach (var row in scope.Dataset(Dataset)) {
            var detailScope = scope.WithRecord(row);
            foreach (var band in Bands) {
                var placed = band.MeasureOnce(detailScope, availableWidth, availableBandHeight, cancellationToken);
                if (placed.Height == 0 && placed.Items.Count == 0) continue;
                yield return placed with { Record = row };
            }
        }
    }
}
