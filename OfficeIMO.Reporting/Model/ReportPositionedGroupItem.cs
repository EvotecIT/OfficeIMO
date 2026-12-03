namespace OfficeIMO.Reporting.Model;

/// <summary>Measures the header, detail and footer bands of each evaluated record group.</summary>
internal sealed class ReportPositionedGroupItem : ReportItem {
    private readonly string _dataset;
    private readonly IReadOnlyList<ReportPositionedBandItem> _headers;
    private readonly ReportPositionedBandItem _detail;
    private readonly IReadOnlyList<ReportPositionedBandItem> _footers;

    internal ReportPositionedGroupItem(string dataset, IReadOnlyList<ReportPositionedBandItem> headers,
        ReportPositionedBandItem detail, IReadOnlyList<ReportPositionedBandItem> footers)
        : base(new ReportRectangle(0, 0, 0,
            headers.Sum(band => band.Rectangle.Height) + detail.Rectangle.Height + footers.Sum(band => band.Rectangle.Height))) {
        _dataset = dataset;
        _headers = headers;
        _detail = detail;
        _footers = footers;
    }

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        foreach (var group in scope.RecordGroups(_dataset)) {
            cancellationToken.ThrowIfCancellationRequested();
            var groupScope = scope.ForGroup(group);
            foreach (var header in _headers) {
                yield return header.MeasureOnce(groupScope, availableWidth, availableBandHeight, cancellationToken);
            }
            foreach (var row in group.Rows) {
                var rowScope = groupScope.Child(null, new[] { row });
                yield return _detail.MeasureOnce(rowScope, availableWidth, availableBandHeight, cancellationToken);
            }
            foreach (var footer in _footers) {
                yield return footer.MeasureOnce(groupScope, availableWidth, availableBandHeight, cancellationToken);
            }
        }
    }
}
