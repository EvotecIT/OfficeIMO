namespace OfficeIMO.Reporting.Model;

/// <summary>Measures the header, detail and footer bands of each evaluated record group.</summary>
internal sealed class ReportPositionedGroupItem : ReportItem {
    private readonly string _dataset;
    private readonly IReadOnlyList<ReportPositionedBandItem> _headers;
    private readonly ReportPositionedBandItem _detail;
    private readonly IReadOnlyList<ReportPositionedBandItem> _footers;
    private readonly ReportPageBreak _betweenGroups;

    internal string Dataset => _dataset;
    internal IReadOnlyList<ReportPositionedBandItem> Headers => _headers;
    internal ReportPositionedBandItem Detail => _detail;
    internal IReadOnlyList<ReportPositionedBandItem> Footers => _footers;
    internal ReportPageBreak BetweenGroups => _betweenGroups;

    internal ReportPositionedGroupItem(string dataset, IReadOnlyList<ReportPositionedBandItem> headers,
        ReportPositionedBandItem detail, IReadOnlyList<ReportPositionedBandItem> footers,
        ReportPageBreak betweenGroups = ReportPageBreak.None)
        : base(new ReportRectangle(0, 0, 0,
            headers.Sum(band => band.Rectangle.Height) + detail.Rectangle.Height + footers.Sum(band => band.Rectangle.Height))) {
        _dataset = dataset;
        _headers = headers;
        _detail = detail;
        _footers = footers;
        _betweenGroups = betweenGroups;
    }

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        var pageBreak = ReportPageBreak.None;
        foreach (var group in scope.RecordGroups(_dataset)) {
            cancellationToken.ThrowIfCancellationRequested();
            var groupScope = scope.ForGroup(group);
            foreach (var header in _headers) {
                var band = header.MeasureOnce(groupScope, availableWidth, availableBandHeight, cancellationToken);
                if (band.Height == 0) continue;
                yield return band with {
                    PageBreak = pageBreak != ReportPageBreak.None ? pageBreak : band.PageBreak,
                    Record = group.Rows.FirstOrDefault()
                };
                pageBreak = ReportPageBreak.None;
            }
            foreach (var row in group.Rows) {
                var rowScope = groupScope.WithRecord(row);
                yield return _detail.MeasureOnce(rowScope, availableWidth, availableBandHeight, cancellationToken)
                    with { PageBreak = pageBreak, Record = row };
                pageBreak = ReportPageBreak.None;
            }
            foreach (var footer in _footers) {
                yield return footer.MeasureOnce(groupScope, availableWidth, availableBandHeight, cancellationToken)
                    with { Record = group.Rows.LastOrDefault() };
            }
            pageBreak = _betweenGroups;
        }
    }
}
