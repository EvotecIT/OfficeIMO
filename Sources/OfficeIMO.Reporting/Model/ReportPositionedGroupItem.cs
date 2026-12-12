using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Measures the header, detail and footer bands of each evaluated record group.</summary>
internal sealed class ReportPositionedGroupItem : ReportItem {
    private readonly string _dataset;
    private readonly IReadOnlyList<ReportPositionedBandItem> _headers;
    private readonly IReadOnlyList<ReportPositionedBandItem> _details;
    private readonly IReadOnlyList<ReportPositionedBandItem> _footers;
    private readonly ReportPageBreak _betweenGroups;

    internal string Dataset => _dataset;
    internal IReadOnlyList<ReportPositionedBandItem> Headers => _headers;
    internal IReadOnlyList<ReportPositionedBandItem> Details => _details;
    internal IReadOnlyList<ReportPositionedBandItem> Footers => _footers;
    internal ReportPageBreak BetweenGroups => _betweenGroups;
    // A nested layout has one header and footer per level, stored outermost first.
    internal bool HasNestedBands { get; init; }
    internal bool HeaderUsesFirstRecord { get; init; }
    internal bool KeepTogether { get; init; }
    internal bool RepeatHeadersOnNewPage { get; init; }

    internal ReportPositionedGroupItem(string dataset, IReadOnlyList<ReportPositionedBandItem> headers,
        ReportPositionedBandItem detail, IReadOnlyList<ReportPositionedBandItem> footers,
        ReportPageBreak betweenGroups = ReportPageBreak.None)
        : this(dataset, headers, [detail], footers, betweenGroups) { }

    internal ReportPositionedGroupItem(string dataset, IReadOnlyList<ReportPositionedBandItem> headers,
        IReadOnlyList<ReportPositionedBandItem> details, IReadOnlyList<ReportPositionedBandItem> footers,
        ReportPageBreak betweenGroups = ReportPageBreak.None)
        : base(new ReportRectangle(0, 0, 0,
            headers.Sum(band => band.Rectangle.Height) + details.Sum(band => band.Rectangle.Height) + footers.Sum(band => band.Rectangle.Height))) {
        _dataset = dataset;
        _headers = headers;
        _details = details;
        _footers = footers;
        _betweenGroups = betweenGroups;
    }

    internal override IEnumerable<ReportBand> Measure(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) =>
        MeasureGroups(scope, availableWidth, availableBandHeight, cancellationToken).SelectMany(bands => bands);

    internal IEnumerable<IEnumerable<ReportBand>> MeasureGroups(ReportScope scope, double availableWidth,
        double availableBandHeight, CancellationToken cancellationToken) {
        var pageBreak = ReportPageBreak.None;
        bool skipEmptySections = _details.Count > 1 || _details.Any(detail => detail.SuppressesIfBlank);
        foreach (var group in scope.RecordGroups(_dataset)) {
            cancellationToken.ThrowIfCancellationRequested();
            yield return MeasureGroup(group, pageBreak, 0);
            pageBreak = _betweenGroups;
        }

        IEnumerable<ReportBand> MeasureGroup(ReportGroupResult group, ReportPageBreak pageBreak, int level) {
            cancellationToken.ThrowIfCancellationRequested();
            var groupScope = scope.ForGroup(group);
            var headerScope = HeaderUsesFirstRecord ? groupScope.WithRecord(group.Rows.FirstOrDefault()) : groupScope;
            List<ReportBand>? repeatedHeaders = RepeatHeadersOnNewPage && _details.Count != 0 ? new() : null;
            int endHeader = HasNestedBands ? level + 1 : _headers.Count;
            for (int i = level; i < endHeader; i++) {
                var header = _headers[i];
                var band = header.MeasureOnce(headerScope, availableWidth, availableBandHeight, cancellationToken);
                if (band.Height == 0) continue;
                repeatedHeaders?.Add(band);
                yield return band with {
                    PageBreak = pageBreak != ReportPageBreak.None ? pageBreak : band.PageBreak,
                    Record = group.Rows.FirstOrDefault()
                };
                pageBreak = ReportPageBreak.None;
            }
            bool leaf = !HasNestedBands || level == _headers.Count - 1;
            if (!leaf) {
                foreach (var child in group.Children) {
                    foreach (var band in MeasureGroup(child, ReportPageBreak.None, level + 1)) yield return band;
                }
            }
            var detailRows = !leaf || _details.Count == 0 ? Array.Empty<DataRow>() : group.Rows;
            foreach (var row in detailRows) {
                var rowScope = groupScope.WithRecord(row);
                foreach (var detail in _details) {
                    var band = detail.MeasureOnce(rowScope, availableWidth, availableBandHeight, cancellationToken);
                    if (skipEmptySections && band.Height == 0 && band.Items.Count == 0) continue;
                    yield return band with {
                        PageBreak = pageBreak, Record = row,
                        RepeatedGroupHeaders = band.Height > 0 && repeatedHeaders is { Count: > 0 } ? repeatedHeaders : null
                    };
                    pageBreak = ReportPageBreak.None;
                }
            }
            int endFooter = HasNestedBands ? level + 1 : _footers.Count;
            for (int i = level; i < endFooter; i++) {
                var footer = _footers[i];
                var band = footer.MeasureOnce(groupScope, availableWidth, availableBandHeight, cancellationToken);
                if (skipEmptySections && band.Height == 0 && band.Items.Count == 0) continue;
                yield return band with {
                    PageBreak = pageBreak != ReportPageBreak.None ? pageBreak : band.PageBreak,
                    Record = group.Rows.LastOrDefault()
                };
                pageBreak = ReportPageBreak.None;
            }
        }
    }
}
